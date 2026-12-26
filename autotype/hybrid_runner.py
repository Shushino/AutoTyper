"""Coordinator for COM-created Word structures and visible keyboard typing."""

from __future__ import annotations

from dataclasses import dataclass, replace
import hashlib
from pathlib import Path
import sys
import time
from tempfile import TemporaryDirectory
from typing import Callable
import zlib

from .actions import KeyPress, Pause
from .hybrid_timing import Personality, Rhythm, render_run_plan
from .config import TypingConfig
from .config import DEFAULT_PAUSE_KEY, DEFAULT_STOP_KEY
from .controller import RunController, RunResult, RunState
from .executors import ActionExecutor
from .focus import FocusError, WordFocusGuard
from .hybrid_model import HybridDocumentPlan, HybridInlineImage, HybridParagraph, HybridTable, HybridPageBreak, HybridTOC
from .hybrid_word import HybridWordAdapter, HybridWordError
from .hotkeys import WindowsSuppressingHotkeyMonitor
from .hybrid_corrections import (
    DelayedCorrection,
    HybridCorrectionStep,
    LocalCorrection,
    build_hybrid_run_plan,
)


class HybridRunError(RuntimeError):
    pass


@dataclass(frozen=True, slots=True)
class HybridRunResult:
    completed_targets: int
    last_target: str | None


class HybridRunner:
    def __init__(
        self,
        *,
        adapter: HybridWordAdapter,
        focus_guard: WordFocusGuard,
        executor: ActionExecutor,
        typing_config: TypingConfig,
        profile: str,
        seed: int | None,
        typo_rate: float = 0.0,
        personality: Personality | None = None,
        progress: bool = False,
        pause_key: str = DEFAULT_PAUSE_KEY,
        stop_key: str = DEFAULT_STOP_KEY,
        hotkey_monitor_factory=WindowsSuppressingHotkeyMonitor,
        controller_factory=RunController,
        status: Callable[[str], None] = print,
    ) -> None:
        self._adapter = adapter
        self._focus = focus_guard
        self._executor = executor
        self._config = typing_config
        self._profile = profile
        self._seed = seed
        self._typo_rate = typo_rate
        self._personality = personality
        self._rhythm = None
        self._progress = progress
        self._pause_key = pause_key
        self._stop_key = stop_key
        self._hotkey_monitor_factory = hotkey_monitor_factory
        self._controller_factory = controller_factory
        self._status = status

    def run(self, plan: HybridDocumentPlan) -> HybridRunResult:
        self._rhythm = Rhythm(self._personality) if self._personality else None
        self._typed = 0
        if self._progress:
            self._total = sum(len(r.text) for _, p in _iter_plan_paragraphs(plan)
                              for r in _split_line_breaks(p.runs) if getattr(r, "text", ""))
        try:
            plan.require_supported()
        except ValueError as exc:
            raise HybridRunError(str(exc)) from exc
        media_scope = TemporaryDirectory(prefix="autotype-hybrid-")
        try:
            image_paths = _materialize_images(plan, Path(media_scope.name))
        except Exception:
            media_scope.cleanup()
            raise
        context = None
        restore_session_options = getattr(self._adapter, "restore_session_options", None)
        try:
            try:
                context = self._adapter.preflight()
            except HybridWordError as exc:
                raise HybridRunError(self._failure_message(None, exc)) from exc
            self._status("[OK] Microsoft Word detected")
            self._status("[OK] Active Word document is editable")
            self._status("[OK] Caret is in the main document body")
            # A picture or table may precede the first typed segment.
            if plan.blocks or plan.stories:
                try:
                    self._run_focus_handoff()
                    self._focus.ensure_word_foreground()
                    self._adapter.confirm_destination(context)
                    if plan.stories:
                        self._status("[Hybrid mode] Preparing headers, footers and page numbering...")
                        self._adapter.prepare_page_stories(context, plan.stories)
                except (FocusError, HybridWordError, HybridRunError, OSError) as exc:
                    if plan.stories:
                        raise HybridRunError(self._failure_message("headers and footers", exc)) from exc
                    raise HybridRunError(f"Hybrid stopped before editing the document. {exc}") from exc
            self._status("[Hybrid mode] Building document structure...")
            if plan.layout and plan.blocks:
                try:
                    applied = self._adapter.apply_page_layout(context, plan.layout)
                except HybridWordError as exc:
                    raise HybridRunError(self._failure_message("page setup", exc)) from exc
                if not applied:
                    self._status("[Hybrid mode] Existing destination layout retained.")
            completed = 0
            self._started = time.monotonic()
            last: str | None = None
            blocks = plan.blocks
            contents = []
            batch_guard = getattr(self._adapter, "batch_guard", None)
            window_check = batch_guard(context) if batch_guard and blocks else None
            for block_index, block in enumerate(blocks, start=1):
                try:
                    if isinstance(block, HybridTOC):
                        last = f"table of contents {block_index}"
                        self._focus.ensure_word_foreground()
                        self._adapter.prepare_paragraph(context, HybridParagraph((), style_name="Normal"))
                        contents.append((self._adapter.reserve_contents(context), block))
                        if block_index < len(blocks):
                            self._adapter.advance_paragraph(context)
                    elif isinstance(block, HybridParagraph):
                        last = f"paragraph {block_index}"
                        self._adapter.prepare_paragraph(context, block)
                        completed += self._type_paragraph(context, block, last, image_paths, window_check)
                        # Selection.InsertBreak(wdPageBreak) already leaves
                        # Word in a fresh paragraph on the following page.
                        ends_on_break = block.runs and isinstance(block.runs[-1], HybridPageBreak)
                        if block_index < len(blocks) and not ends_on_break:
                            self._adapter.advance_paragraph(context)
                    else:
                        table = self._adapter.create_table(context, block)
                        for row_index, row in enumerate(block.rows, start=1):
                            for column_index, cell in enumerate(row, start=1):
                                last = f"table {block_index}, cell {row_index},{column_index}"
                                self._adapter.prepare_cell(context, table, row_index, column_index, cell)
                                completed += self._type_paragraph(
                                    context, cell.paragraphs[0], last, image_paths, window_check
                                )
                        if block_index < len(blocks):
                            self._adapter.move_after_table(context, table)
                except (HybridWordError, FocusError, HybridRunError, OSError) as exc:
                    raise HybridRunError(self._failure_message(last, exc)) from exc
            if getattr(context, "layout_spans", None):
                try:
                    self._focus.ensure_word_foreground()
                    self._adapter.finish_layout(context)
                except (HybridWordError, FocusError) as exc:
                    raise HybridRunError(self._failure_message("character formatting", exc)) from exc
            if contents:
                try:
                    self._focus.ensure_word_foreground()
                    self._status("[Hybrid mode] Generating table of contents...")
                    self._adapter.populate_contents(context, contents)
                except (HybridWordError, FocusError) as exc:
                    raise HybridRunError(self._failure_message("table of contents", exc)) from exc
            return HybridRunResult(completed, last)
        finally:
            if restore_session_options is not None and context is not None:
                active_failure = sys.exc_info()[1]
                try:
                    restore_session_options(context)
                except Exception as restore_failure:
                    if active_failure is not None:
                        try:
                            active_failure.add_note(f"Hybrid session option restoration also failed: {restore_failure}")
                        except Exception:
                            pass
                    else:
                        raise HybridRunError(
                            f"Hybrid session completed but Word option restoration failed: {restore_failure}"
                        ) from restore_failure
            media_scope.cleanup()

    def _type_paragraph(
        self,
        context,
        paragraph: HybridParagraph,
        target: str,
        image_paths: dict[HybridInlineImage, Path],
        window_check=None,
    ) -> int:
        completed = 0
        items = tuple(_split_line_breaks(paragraph.runs))
        for run_index, item in enumerate(items, start=1):
            if item is None:
                self._focus.ensure_word_foreground()
                self._adapter.insert_line_break(context)
                continue
            if isinstance(item, HybridPageBreak):
                self._focus.ensure_word_foreground()
                self._adapter.insert_page_break(context)
                continue
            if isinstance(item, HybridInlineImage):
                self._focus.ensure_word_foreground()
                if item.placement is None:
                    self._adapter.insert_inline_image(context, image_paths[item], item)
                else:
                    self._adapter.insert_floating_image(context, image_paths[item], item)
                continue
            run = item
            if not run.text:
                continue
            self._adapter.prepare_run(context, run)
            self._focus.ensure_word_foreground()
            run_id = f"{target}, run {run_index}"
            lease = self._capture_lease(context, run_id)
            plan = build_hybrid_run_plan(
                run.text,
                run_id=run_id,
                profile=self._profile,
                typo_rate=self._typo_rate,
                seed=_segment_seed(self._seed, target, run_index),
                recognition_words=self._personality.recognition_words if self._personality else 4,
            )
            actions = self._render_run_plan(plan, run, target, run_index,
                                            boundary=_ends_line(items, run_index))
            self._validate_actions(actions)
            if completed == 0:
                self._status(f"[Hybrid mode] Typing {target}...")
            resume_check = {"required": False, "paused": False}

            def status_callback(state: RunState, _: str, resume_check=resume_check) -> None:
                if state == RunState.PAUSED:
                    resume_check["paused"] = True
                elif state == RunState.RUNNING and resume_check["paused"]:
                    resume_check["required"] = True

            executor = _ResumeCheckedExecutor(
                self._executor, self._adapter, context, self._focus, resume_check, lease, run, window_check,
                batch=not self._typo_rate and getattr(self._adapter, "allow_batching", True),
            )
            controller = self._controller_factory(executor=executor, config=self._config, status_callback=status_callback)
            monitor = self._hotkey_monitor_factory(
                controller=controller,
                pause_key=self._pause_key,
                stop_key=self._stop_key,
                poll_interval_seconds=self._config.poll_interval_seconds,
            )
            try:
                monitor.start()
                result = controller.run(actions, countdown_seconds=0)
            finally:
                monitor.close()
            if result.state == RunState.STOPPED:
                raise HybridRunError("Hybrid typing was stopped by the emergency stop control.")
            executor.flush()
            if self._progress:
                self._typed += len(run.text)
                elapsed = max(0.001, time.monotonic() - self._started)
                rate = self._typed / elapsed
                self._status(f"[Hybrid] {self._typed/self._total:.1%} | {rate*12:.1f} net WPM | "
                             f"ETA {(self._total-self._typed)/rate:.0f}s")
            if run.layout_span and lease is not None:
                context.layout_spans.append((lease.run_start, lease.logical_caret, run))
            completed += 1
        return completed

    def _render_run_plan(self, plan, run, target: str, run_index: int, *, boundary=False) -> list[object]:
        return render_run_plan(plan, self._profile, self._config.words_per_minute,
                               _segment_seed(self._seed, f"{target}:timing", run_index), boundary=boundary,
                               rhythm=self._rhythm)

    def _run_focus_handoff(self) -> None:
        countdown = self._config.countdown_seconds
        if countdown <= 0:
            return

        self._status("[Hybrid mode] Switch to the Word document and leave it in the foreground.")

        def status_callback(state: RunState, message: str) -> None:
            if state == RunState.COUNTDOWN and message != "Countdown":
                self._status(f"Countdown: {message}")

        controller = self._controller_factory(
            executor=self._executor,
            config=self._config,
            status_callback=status_callback,
        )
        monitor = self._hotkey_monitor_factory(
            controller=controller,
            pause_key=self._pause_key,
            stop_key=self._stop_key,
            poll_interval_seconds=self._config.poll_interval_seconds,
        )
        try:
            monitor.start()
            result: RunResult = controller.run((), countdown_seconds=countdown)
        finally:
            monitor.close()
        if result.state == RunState.STOPPED:
            raise HybridRunError("Hybrid focus handoff was stopped by the emergency stop control.")

    def _capture_lease(self, context, target: str):
        capture = getattr(self._adapter, "capture_run_lease", None)
        if capture is None:
            return None
        return capture(context, target)

    @staticmethod
    def _validate_actions(actions) -> None:
        navigation_keys = {
            "LEFT", "RIGHT", "UP", "DOWN", "HOME", "END",
            "PAGEUP", "PAGEDOWN", "CTRL+LEFT", "CTRL+RIGHT",
            "CTRL+SHIFT+LEFT", "CTRL+SHIFT+RIGHT",
            "SHIFT+LEFT", "SHIFT+RIGHT", "CTRL+A",
        }
        for action in actions:
            if not isinstance(action, KeyPress):
                continue
            key = action.key.upper()
            parts = set(key.split("+"))
            if key != "BACKSPACE" and parts.intersection({"BACKSPACE", "DELETE"}):
                raise HybridRunError(
                    f"Hybrid generated unsafe cursor-modifying action {action.key!r}; refusing to execute this segment."
                )
            if key in navigation_keys or parts.intersection({"LEFT", "RIGHT", "UP", "DOWN", "HOME", "END"}):
                raise HybridRunError(
                    f"Hybrid generated unsafe cursor-navigation action {action.key!r}; refusing to execute this segment."
                )

    @staticmethod
    def _failure_message(last: str | None, exc: Exception) -> str:
        target = last or "the initial destination"
        return f"Hybrid mode stopped near {target}. The document may be partially modified; inspect it and use Word's Undo (Ctrl+Z) manually if needed. {exc}"


def _segment_seed(seed: int | None, target: str, run_index: int) -> int | None:
    if seed is None:
        return None
    return zlib.crc32(f"{seed}:{target}:{run_index}".encode("utf-8"))


def _ends_line(items, run_index):
    # run_index is one-based, so it also indexes the next item.
    return run_index == len(items) or items[run_index] is None or isinstance(items[run_index], HybridPageBreak)


def _split_line_breaks(items):
    for item in items:
        if isinstance(item, (HybridInlineImage, HybridPageBreak)) or "\n" not in item.text:
            yield item
            continue
        for i, part in enumerate(item.text.split("\n")):
            if i:
                yield None
            if part:
                yield replace(item, text=part)


def _materialize_images(plan: HybridDocumentPlan, directory: Path) -> dict[HybridInlineImage, Path]:
    """Write each unique media payload once, without broad ZIP extraction."""
    paths: dict[HybridInlineImage, Path] = {}
    by_digest: dict[tuple[str, str], Path] = {}
    for _, paragraph in _iter_plan_paragraphs(plan):
        for item in paragraph.runs:
            if not isinstance(item, HybridInlineImage):
                continue
            digest = hashlib.sha256(item.image_data).hexdigest()
            suffix = Path(item.media_name).suffix.lower()
            if not suffix or len(suffix) > 10 or not suffix[1:].isalnum():
                suffix = ".bin"
            key = (digest, suffix)
            path = by_digest.get(key)
            if path is None:
                path = directory / f"{digest}{suffix}"
                path.write_bytes(item.image_data)
                by_digest[key] = path
            paths[item] = path
    return paths


def _iter_plan_paragraphs(plan: HybridDocumentPlan):
    for index, block in enumerate(plan.blocks, 1):
        if isinstance(block, HybridParagraph):
            yield f"paragraph {index}", block
        elif isinstance(block, HybridTable):
            for r, row in enumerate(block.rows, 1):
                for c, cell in enumerate(row, 1):
                    for paragraph in cell.paragraphs:
                        yield f"table {index}, cell {r},{c}", paragraph


def preview_timing(plan, *, profile, wpm, typo_rate, seed, personality=None):
    """Sum the same seeded pauses as live typing without loading an executor."""
    seconds = 0.0
    rhythm = Rhythm(personality) if personality else None
    local = delayed = 0
    for target, paragraph in _iter_plan_paragraphs(plan):
        items = tuple(_split_line_breaks(paragraph.runs))
        for index, run in enumerate(items, 1):
            if not getattr(run, "text", ""):
                continue
            segment = build_hybrid_run_plan(
                run.text, run_id=f"{target}, run {index}", profile=profile,
                typo_rate=typo_rate, seed=_segment_seed(seed, target, index),
                recognition_words=personality.recognition_words if personality else 4,
            )
            actions = render_run_plan(segment, profile, wpm, _segment_seed(seed, f"{target}:timing", index),
                                      boundary=_ends_line(items, index), rhythm=rhythm)
            seconds += sum(a.seconds for a in actions if isinstance(a, Pause))
            local += sum(isinstance(e, LocalCorrection) for e in segment.events)
            delayed += sum(isinstance(e, DelayedCorrection) for e in segment.events)
    return seconds, local, delayed


class _ResumeCheckedExecutor:
    def __init__(self, delegate: ActionExecutor, adapter: HybridWordAdapter, context, focus: WordFocusGuard,
                 resume_check, lease, run, window_check=None, *, batch=True) -> None:
        self._delegate = delegate
        self._adapter = adapter
        self._context = context
        self._focus = focus
        self._resume_check = resume_check
        self._lease = lease
        self._run = run
        self._selected_correction: DelayedCorrection | None = None
        self._window_check = window_check
        self._batch = batch and window_check is not None and lease is not None
        self._pending = ""

    def flush(self) -> None:
        if self._pending:
            self._adapter.observe_batch(self._context, self._lease, self._pending)
            self._pending = ""

    def _check_window(self):
        if self._window_check is not None:
            self._window_check()
        elif self._lease is not None:
            self._focus.ensure_word_foreground()

    def type_text(self, text: str) -> None:
        self._revalidate_if_needed()
        self._check_window()
        if self._batch:
            self._delegate.type_text(text)
            self._pending += text
            if len(self._pending) >= 16 or text in "\r\n\t":
                self.flush()
            return
        self._delegate.type_text(text)
        if self._lease is not None:
            observe = getattr(self._adapter, "observe_typed_text", None)
            if observe is not None:
                observe(self._context, self._lease, text)
            else:
                self._lease.record_text(text)

    def press_key(self, key: str) -> None:
        self.flush()
        self._revalidate_if_needed()
        if self._lease is not None and key.upper() == "BACKSPACE":
            check = getattr(self._adapter, "check_trailing_backspace", None)
            if check:
                check(self._context, self._lease)
        self._check_window()
        self._delegate.press_key(key)
        if self._lease is not None and key.upper() == "BACKSPACE":
            observe = getattr(self._adapter, "observe_trailing_backspace", None)
            if observe is not None:
                observe(self._context, self._lease)
            else:
                self._lease.record_backspace()

    def execute_hybrid_correction_step(self, step: HybridCorrectionStep) -> None:
        self.flush()
        self._revalidate_if_needed()
        self._check_window()
        if self._lease is None:
            raise HybridRunError("Hybrid delayed correction requires an owned run lease.")
        if step.phase == "select":
            self._adapter.select_delayed_correction(self._context, self._lease, step.correction)
            self._selected_correction = step.correction
        elif step.phase == "delete":
            self._adapter.delete_delayed_correction(self._context, self._lease, step.correction, self._delegate)
            self._selected_correction = None
        elif step.phase == "prepare":
            self._adapter.prepare_run(self._context, self._run)
        elif step.phase == "restore":
            self._adapter.restore_delayed_correction(self._context, self._lease, step.correction)
        else:  # pragma: no cover - defensive guard
            raise HybridRunError(f"Unknown Hybrid correction phase: {step.phase!r}")

    def _revalidate_if_needed(self) -> None:
        if self._resume_check["required"]:
            self._focus.ensure_word_foreground()
            self.flush()
            if self._lease is not None and self._selected_correction is not None:
                self._adapter.resume_delayed_selection(self._context, self._lease, self._selected_correction)
            elif self._lease is not None:
                self._adapter.resume_run(self._context, self._lease, self._run)
            else:
                self._adapter.revalidate(self._context)
            self._resume_check["required"] = False
