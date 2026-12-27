"""Focus-independent Hybrid playback into private Office XML parts."""

from __future__ import annotations

import hashlib
from io import BytesIO
import json
import os
import random
import tempfile
import sys
import time
from dataclasses import asdict, dataclass
from pathlib import Path
from zipfile import ZipFile, BadZipFile
from .storage import check_archive, replace_state

from .office import adapter_for
from lxml import etree as ET

from .actions import KeyPress, Pause, TypeText
from .hybrid_corrections import (DelayedCorrection, HybridCorrectionStep, LocalCorrection,
                                 build_hybrid_run_plan)
from .hybrid_runner import _segment_seed
from .hybrid_timing import Personality, Rhythm, render_run_plan


@dataclass(frozen=True)
class Options:
    profile: str = "natural"
    speed: float = 55
    typo_rate: float = 0
    seed: int = 42
    personality: Personality | None = None

    def __post_init__(self):
        if not 0 < self.speed < float("inf") or not 0 <= self.typo_rate <= .1:
            raise ValueError("Use positive WPM and a typo rate from 0 to 0.10")


@dataclass
class Result:
    characters: int = 0
    seconds: float = 0
    local: int = 0
    delayed: int = 0
    completed: int = 0


class Buffer:
    """Local editing range. No OS input, clipboard or active window access."""

    def __init__(self):
        self.text = ""
        self.caret = 0
        self.selected = None

    def apply(self, action):
        if isinstance(action, TypeText):
            self.text = self.text[:self.caret] + action.text + self.text[self.caret:]
            self.caret += len(action.text)
        elif isinstance(action, KeyPress):
            if action.key != "BACKSPACE" or not self.caret:
                raise ValueError("Invalid local correction")
            self.text = self.text[:self.caret-1] + self.text[self.caret:]
            self.caret -= 1
        elif isinstance(action, HybridCorrectionStep):
            fix = action.correction
            start, end = fix.target_start, fix.target_end
            if action.phase == "select":
                if self.text[start:end] != fix.expected_wrong_text:
                    raise ValueError("Correction target changed")
                self.selected = fix
            elif action.phase == "delete":
                if self.selected != fix:
                    raise ValueError("Missing selection")
                self.text = self.text[:start] + self.text[end:]
                self.caret, self.selected = start, None
            elif action.phase == "restore":
                self.caret = fix.return_offset + len(fix.correct_text) - len(fix.expected_wrong_text)
                if self.caret != len(self.text):
                    raise ValueError("Correction did not restore the typing position")
            elif action.phase != "prepare":
                raise ValueError("Unexpected correction phase")
        else:
            raise TypeError("Unexpected background action")


def _parse(data):
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD declarations are unsupported in Word parts")
    return root


def _xml(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _convert_doc(source):
    """Convert a private snapshot in a separate, hidden Word instance."""
    import shutil
    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError as exc:
        raise ValueError("Legacy DOC requires Microsoft Word and pywin32") from exc
    with tempfile.TemporaryDirectory() as folder:
        snapshot = Path(folder) / "original.doc"
        converted = snapshot.with_suffix(".docx")
        shutil.copyfile(source, snapshot)
        pythoncom.CoInitialize()
        try:
            word = DispatchEx("Word.Application")
            if word.Visible or word.Documents.Count:
                raise ValueError("Could not isolate Word for DOC conversion")
            from .office_legacy import cleanup
            with cleanup() as defer:
                defer(word.Quit, SaveChanges=0)
                word.AutomationSecurity = 3
                word.DisplayAlerts = 0
                doc = word.Documents.Open(str(snapshot), ReadOnly=True, Visible=False,
                                          AddToRecentFiles=False, PasswordDocument="")
                defer(doc.Close, SaveChanges=0)
                if doc.HasVBProject:
                    raise ValueError("Macro-enabled documents are unsupported")
                doc.SaveAs2(str(converted), FileFormat=12, AddToRecentFiles=False)
        except pythoncom.com_error as exc:
            raise ValueError("Word could not convert the legacy DOC. Check Word and the input file.") from exc
        finally:
            doc = word = None
            pythoncom.CoUninitialize()
        return converted.read_bytes()


def navigation_delay(previous, current, context, seed):
    """Seconds for slide review, tab changes, or moving to the next cell."""
    rng = random.Random(seed)
    if context == "formula":
        delay = rng.uniform(.35, 1.1)
    else:
        delay = 0
    if not previous or current == previous:
        return delay
    if "!" in current:
        same = current.rsplit("!", 1)[0] == previous.rsplit("!", 1)[0]
        return delay + (rng.uniform(.09, .32) if same else rng.uniform(.7, 2.1))
    if current.startswith("Slide "):
        same = current.split()[:2] == previous.split()[:2]
        return delay + (rng.uniform(.25, .75) if same else rng.uniform(1, 3))
    return delay


class Package:
    """Keep the source layout and clear only text that will be typed."""

    def __init__(self, source):
        self.source = Path(source).resolve()
        suffix = self.source.suffix.lower()
        self.adapter = adapter_for(self.source)
        with self.source.open("rb") as handle:
            self.digest = hashlib.file_digest(handle, "sha256").hexdigest()
        self.parts = {}
        self.runs = []
        self.targets = {}
        self.contexts = {}
        self.shared_text = {}
        self.locations = []
        self.embedded = set()
        self.drawings = set()
        self._archive = self.source
        if suffix == ".doc":
            self._archive = BytesIO(_convert_doc(self.source))
        elif suffix in {".ppt", ".xls"}:
            from .office_legacy import convert
            self._archive = BytesIO(convert(self.source))
        with ZipFile(self._archive) as archive:
            check_archive(archive)
            names = dict.fromkeys(archive.namelist())
            if self.adapter.main not in names or len(names) != len(archive.infolist()):
                raise ValueError("Missing main document or duplicate package entries")
            if any(n.lower().endswith("vbaproject.bin") or n.lower().startswith("_xmlsignatures/") for n in names):
                raise ValueError("Signed and macro-enabled packages are unsupported")

            def read(name, *, editable=True):
                if name not in names:
                    raise ValueError(f"Missing Office part: {name}")
                if not editable:
                    return _parse(archive.read(name))
                if name not in self.parts:
                    self.parts[name] = _parse(archive.read(name))
                return self.parts[name]

            self.adapter.collect(self, names, read)
        self.total = sum(len(text) for _, text, _ in self.runs)

    def add_segment(self, nodes, boundary, context, location=""):
        self.locations.append(location)
        key = nodes[0]
        if key in self.targets:
            # Shared text can appear at multiple locations. Each occurrence
            # plays, but all occurrences refer to the same original XML.
            self.runs.append((key, self.shared_text[key], boundary))
            return
        self.runs.append((key, "".join(n.text for n in nodes), boundary))
        self.targets[key] = [(n, len(n.text)) for n in nodes]
        self.contexts[key] = context
        self.shared_text[key] = self.runs[-1][1]
        for n in nodes:
            n.text = None

    def preview(self, limit=1500):
        lines = []
        size = 0
        for _, text, boundary in self.runs:
            lines.append(text + ("\n" if boundary else ""))
            size += len(lines[-1])
            if size >= limit:
                break
        return "".join(lines)[:limit]

    def verify(self, path):
        with ZipFile(self._archive) as original, ZipFile(path) as output:
            check_archive(original)
            check_archive(output)
            if original.namelist() != output.namelist():
                raise ValueError("Package inventory mismatch")
            for name in original.namelist():
                a, b = original.read(name), output.read(name)
                if name in self.parts:
                    a, b = _xml(_parse(a)), _xml(_parse(b))
                if a != b:
                    raise ValueError(f"Verification failed for {name}")

    def save(self, output, *, before_publish=None, verified=None):
        output = Path(output).resolve()
        if output.suffix.lower() != self.adapter.extension or output.exists():
            raise ValueError(f"Choose a new {self.adapter.extension} output path")
        with self.source.open("rb") as source:
            if hashlib.file_digest(source, "sha256").hexdigest() != self.digest:
                raise ValueError("Source changed during playback")
        with tempfile.TemporaryDirectory(dir=output.parent) as folder:
            candidate = Path(folder) / ("result" + self.adapter.extension)
            with ZipFile(self._archive) as original, ZipFile(candidate, "w") as dest:
                check_archive(original)
                for entry in original.infolist():
                    name = entry.filename
                    data = _xml(self.parts[name]) if name in self.parts else original.read(entry)
                    dest.writestr(entry, data)
            self.verify(candidate)
            if verified:
                verified(candidate)
            # Atomically publish without replacing an existing file.
            _publish(candidate, output, before_publish)

    def play(self, options, *, wait=time.sleep, update=None, checkpoint=None, resume=False, dry=False,
             restoring=None):
        # Rebuild the verified prefix without sleeps or keyboard input. This
        # also restores vocabulary and fatigue without unpickling any state.
        if resume and checkpoint is None:
            raise ValueError("Resume requires a checkpoint")
        if dry:
            wait = None
        skip = checkpoint.load(self, options) if resume else 0
        if checkpoint and not resume and not dry:
            checkpoint.create(self, options)
        prefix = hashlib.sha256()
        result = Result()
        rhythm = Rhythm(options.personality) if options.personality else None
        for index, (node, text, boundary) in enumerate(self.runs, 1):
            plan = build_hybrid_run_plan(text, run_id=str(index), profile=options.profile,
                typo_rate=0 if self.contexts[node] == "formula" else options.typo_rate,
                seed=_segment_seed(options.seed, "package", index),
                recognition_words=options.personality.recognition_words if options.personality else 4)
            actions = render_run_plan(plan, options.profile, options.speed,
                _segment_seed(options.seed, "package:timing", index), rhythm=rhythm, boundary=boundary,
                context=self.contexts[node])
            if rhythm and self.locations[index - 1]:
                delay = navigation_delay(self.locations[index - 2] if index > 1 else "",
                                         self.locations[index - 1], self.contexts[node],
                                         _segment_seed(options.seed, "navigation", index))
                if delay:
                    actions.insert(0, Pause(delay))
            if index <= skip and restoring:
                restoring(index, skip)
            buf = Buffer()
            for action in actions:
                if isinstance(action, Pause):
                    result.seconds += action.seconds
                    if wait and index > skip:
                        wait(action.seconds)
                elif index > skip:
                    buf.apply(action)
                    if update and index > skip:
                        update(result, buf.text, self.total)
            if index <= skip:
                buf.text, buf.caret = text, len(text)
            if buf.text != text or buf.caret != len(text) or buf.selected is not None:
                raise ValueError(f"Text verification failed at segment {index}")
            offset = 0
            for target, length in self.targets[node]:
                target.text = buf.text[offset:offset + length]
                offset += length
            result.local += sum(isinstance(e, LocalCorrection) for e in plan.events)
            result.delayed += sum(isinstance(e, DelayedCorrection) for e in plan.events)
            result.characters += len(text)
            result.completed = index
            if checkpoint:
                prefix.update(buf.text.encode("utf-8") + b"\0")
                if index == skip and checkpoint.state.get("prefix") != prefix.hexdigest():
                    raise ValueError("Checkpoint prefix did not verify")
                if index > skip and not dry:
                    checkpoint.commit(result, prefix.hexdigest())
        return result


def _publish(candidate, output, before_publish=None):
    # A transient file lock may clear. An existing destination is never replaced.
    for attempt in range(4):
        if before_publish:
            before_publish()
        try:
            if os.name == "nt":
                os.rename(candidate, output)
            else:
                os.link(candidate, output)
            return
        except PermissionError:
            if attempt == 3:
                raise
            time.sleep(0.15 * (attempt + 1))


class Checkpoint:
    """Atomic, text-free autosave at completed text-node boundaries."""

    def __init__(self, path, on_create=None):
        self.on_create = on_create
        self.path = Path(path).resolve()
        if self.path.suffix.lower() != ".atstate":
            raise ValueError("Checkpoint files must end in .atstate")

    @staticmethod
    def identity(package, options):
        return dict(version=2, source=package.digest, options=asdict(options))

    def create(self, package, options):
        self.state = dict(self.identity(package, options), completed=0, prefix="", total=len(package.runs))
        self._write(new=True)
        if self.on_create:
            self.on_create()

    def load(self, package, options):
        self.state = json.loads(self.path.read_text(encoding="utf-8"))
        if not isinstance(self.state, dict) or any(
            self.state.get(k) != v for k, v in self.identity(package, options).items()
        ):
            raise ValueError("The source or typing settings changed since the checkpoint")
        count = self.state.get("completed")
        if type(count) is not int or not 0 <= count <= len(package.runs):
            raise ValueError("Invalid checkpoint position")
        return count

    def _write(self, new=False):
        with tempfile.TemporaryDirectory(dir=self.path.parent) as directory:
            tmp = Path(directory) / "state"
            tmp.write_text(json.dumps(self.state), encoding="utf-8")
            if new:
                _publish(tmp, self.path)
            else:
                replace_state(tmp, self.path)

    def commit(self, result, digest):
        self.state.update(completed=result.completed, prefix=digest)
        self._write()


def run_background(args, settings):
    if not args.file or (not args.dry_run and not args.output):
        raise SystemExit("Use --file with a supported Office file and a new --output path")
    seed = args.seed if args.seed is not None else (42 if args.checkpoint else random.randrange(2**32))
    options = Options(settings.profile, settings.speed, settings.typo_rate, seed, args.personality)
    stage = "load"
    try:
        package = Package(args.file)
        if args.output and (args.output.exists() or args.output.suffix.lower() != package.adapter.extension
                            or not args.output.parent.is_dir()):
            raise ValueError(f"Choose a new {package.adapter.extension} output path")
        fmt = package.adapter.extension[1:].upper()
        print(f"Background {fmt} | {len(package.parts)} parts | {package.total} characters | seed {seed}")
        checkpoint = Checkpoint(args.checkpoint) if args.checkpoint else None
        started = last = time.monotonic()
        initial = None

        def progress(result, text, total):
            nonlocal last, initial
            if initial is None:
                initial = result.characters
            now = time.monotonic()
            if now - last < 1:
                return
            last = now
            done = result.characters + len(text)
            rate = (done - initial) / (now - started)
            if rate:
                print(f"{done/max(total,1):.1%} | {rate*12:.1f} net WPM | ETA {(total-done)/rate:.0f}s", flush=True)

        stage = "playback"
        result = package.play(options, wait=None if args.dry_run else time.sleep,
                              update=progress if settings.progress and not args.dry_run else None,
                              checkpoint=checkpoint if args.resume or not args.dry_run else None,
                              resume=args.resume, dry=args.dry_run)
        stage = "verification and save"
        if args.dry_run:
            with tempfile.TemporaryDirectory() as folder:
                package.save(Path(folder) / ("check" + package.adapter.extension))
        else:
            package.save(args.output)
            print(f"Saved {args.output}")
        print(f"Verified {result.completed} segments | {result.seconds:.1f}s planned pauses | "
              f"{result.local} immediate, {result.delayed} delayed fixes")
        return 0
    except KeyboardInterrupt:
        print("Stopped. Only completed segments are recoverable with a checkpoint.", file=sys.stderr)
        return 130
    except (OSError, BadZipFile, ValueError, ET.XMLSyntaxError) as exc:
        if args.error_report:
            try:
                with args.error_report.open("x", encoding="utf-8") as stream:
                    json.dump(dict(stage=stage, kind=type(exc).__name__, detail=str(exc), seed=seed),
                              stream, indent=2)
            except OSError as report_error:
                print(f"Could not write error report: {report_error}", file=sys.stderr)
        raise SystemExit(str(exc)) from exc
