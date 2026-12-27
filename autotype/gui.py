"""AutoTyper Studio. The worker has no access to the system keyboard."""
from __future__ import annotations

import json
import os
import queue
import tempfile
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

from .background import Options, Package, Checkpoint
from .office import FORMATS, adapter_for
from .session import Session, digest
from .hybrid_timing import Personality


class Control:
    def __init__(self):
        self.session = None
        self.stopped = threading.Event()
        self.paused = threading.Event()
        self.start = time.monotonic()
        self.idle = 0.0

    def wait(self, seconds):
        while seconds > 0 or self.paused.is_set():
            if self.stopped.is_set():
                raise InterruptedError("Stopped at the last completed segment")
            start = time.monotonic()
            paused = self.paused.is_set()
            self.stopped.wait(min(0.05, seconds) if not paused else 0.05)
            elapsed = time.monotonic() - start
            if paused:
                self.idle += elapsed
            else:
                seconds -= elapsed
        if self.stopped.is_set():
            raise InterruptedError("Stopped at the last completed segment")


def worker(events, control, source, output, options, dry, resume):
    try:
        extension = adapter_for(source).extension
        if output.exists() or output.suffix.lower() != extension or not output.parent.is_dir():
            raise ValueError(f"Choose a new {extension} in an existing folder")
        checkpoint = Checkpoint(output.with_suffix(".atstate"), control.session.started if control.session else None)
        if not resume and checkpoint.path.exists():
            raise ValueError("Checkpoint exists. Select Resume checkpoint or choose another output.")
        job = Package(source)
        last = 0
        initial = None
        history = []
        previous = ""
        position = 0

        def update(result, text, total):
            nonlocal last, initial, previous, position
            control.wait(0)
            if initial is None:
                initial = result.characters
            if result.completed != position:
                history.append(previous + ("\n" if previous and job.runs[position][2] else ""))
                del history[:-12]
                position = result.completed
            previous = text
            now = time.monotonic()
            if now - last < 0.08:
                return
            last = now
            done = result.characters + len(text)
            speed = (done - initial) / max(0.001, now - control.start - control.idle)
            eta = max(0, total - done) / max(speed, 0.001)
            status = f"{done:,} / {total:,} characters"
            if job.locations[position]:
                status = job.locations[position] + "  ·  " + status
            if not dry:
                elapsed = now - control.start - control.idle
                status += (f"  ·  {12*speed:.1f} WPM  ·  {elapsed/60:.1f} min active"
                           f"  ·  {eta/60:.1f} min left  ·  {result.local + result.delayed} fixes")
            events.put(("progress", done / max(total, 1), status, ("".join(history) + text)[-1500:]))

        def restore(index, count):
            control.wait(0)
            if index == 1 or index % 50 == 0:
                events.put(("phase", f"Restoring segment {index:,} of {count:,}"))

        result = job.play(options, wait=None if dry else control.wait, update=update, dry=dry,
                          checkpoint=checkpoint, resume=resume, restoring=restore)
        control.wait(0)
        events.put(("phase", "Verifying document"))
        if dry:
            with tempfile.TemporaryDirectory() as folder:
                job.save(Path(folder) / ("verified" + extension))
            status = "Dry run verified"
        else:
            def publishing(candidate):
                if json.loads(checkpoint.path.read_text(encoding="utf-8")) != checkpoint.state:
                    raise ValueError("Checkpoint changed before publication")
                control.session.publishing(candidate, digest(checkpoint.path))

            job.save(output, before_publish=lambda: control.wait(0),
                     verified=publishing if control.session else None)
            if control.session:
                control.session.advance()
            status = "Saved and verified"
            try:
                if json.loads(checkpoint.path.read_text(encoding="utf-8")) == checkpoint.state:
                    checkpoint.path.unlink()
            except (ValueError, OSError):
                status += " (checkpoint retained)"
        detail = (f"{result.characters:,} characters    ·    {result.seconds/60:.1f} min planned    ·    "
                  f"{result.local} immediate and {result.delayed} delayed corrections")
        events.put(("done", status, detail, job.preview()))
    except Exception as exc:
        events.put(("error", "Stopped" if control.stopped.is_set() else "Check your settings or file", str(exc)))


class Studio:
    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.control = None
        self.closing = False
        self.batch = []
        self.pending = []
        self.history = []
        self.last_output = None
        self.draft = False
        self.preset_file = Path(os.getenv("APPDATA", Path.home())) / "AutoTyper" / "studio-presets.json"
        try:
            self.presets = json.loads(self.preset_file.read_text(encoding="utf-8"))
            if not isinstance(self.presets, dict):
                self.presets = {}
        except (OSError, ValueError):
            self.presets = {}
        self.presets = {k: v for k, v in self.presets.items()
                        if isinstance(v, dict) and isinstance(v.get("review", True), bool)}
        from .studio_view import build
        build(self, root)
        self.session = Session(self.preset_file.with_name("studio-queue.json"))
        if self.session.path.exists():
            self.restore_queue()

    def lock_recovery(self, locked):
        for widget in self.inputs:
            if widget is not self.start_button:
                widget.state(["disabled" if locked else "!disabled"])
        self.start_button.configure(text="Resume" if locked else "Start typing")

    def restore_queue(self, *, continuing=False):
        try:
            self.session.acquire()
            data = self.session.load()
            jobs = [(Path(src), Path(dest)) for src, dest in data["jobs"]]
            index = data["index"]
            if index == len(jobs):
                self.session.clear()
                self.lock_recovery(False)
                self.session.release()
                return False
            if set(data["values"]) != set(self.values):
                raise ValueError("Saved typing settings are incompatible")
            for key, value in data["values"].items():
                self.values[key].set(value)
            self.name.set(data["name"])
            self.review.set(data["review"])
            src, dest = jobs[index]
            self.source.set(str(src))
            self.output.set(str(dest))
            self.batch = jobs[index+1:]
            self.jobs.configure(text=f"Jobs ({len(jobs)-index})")
            self.history = [f"Completed    {a.name} → {b}" for a,b in jobs[:index]]
            if index:
                self.last_output = jobs[index-1][1]
                for button in self.results:
                    button.state(["!disabled"])
            checkpoint = dest.with_suffix(".atstate")
            if data.get("draft"):
                self.draft = True
                self.resume.set(data["manual"])
                self.lock_recovery(False)
                self.session.clear()
                self.session.release()
                self.status.set("Draft restored")
                return False
            self.draft = False
            self.resume.set(data["manual"] or data["active"] or checkpoint.exists())
            self.status.set(f"Ready to resume   ·   File {index+1} of {len(jobs)}")
            detail = f"{index} completed   ·   {len(self.batch)} queued"
            self.bar["value"] = 0
            if self.resume.get():
                state = json.loads(checkpoint.read_text(encoding="utf-8"))
                if not isinstance(state, dict) or state.get("version") != 2:
                    raise ValueError("Invalid checkpoint")
                count = state["completed"]
                total = state.get("total", 0)
                if type(count) is not int or type(total) is not int or not 0 <= count <= total:
                    raise ValueError("Invalid checkpoint progress")
                detail += f"   ·   {count} of {total} segments saved" if total else f"   ·   Saved segments: {count}"
                if total:
                    self.bar["value"] = count / total
            self.lock_recovery(True)
            self.info.set(detail)
            if not continuing:
                self.session.release()
            return True
        except (ValueError, OSError, TypeError, KeyError) as exc:
            self.session.release()
            self.lock_recovery(False)
            self.status.set("Restore the checkpoint or forget the queue in Jobs")
            self.info.set(f"Could not restore queue. {exc}")
            return False

    def start_or_resume(self):
        if self.control:
            return
        if self.session.path.exists():
            if not self.restore_queue(continuing=True):
                return
            self.start(False, continuing=True)
        else:
            self.start(False)

    def forget_queue(self, window):
        from tkinter.messagebox import askyesno
        if self.control or not askyesno("Forget saved queue?",
                "Remove the saved queue? Documents and individual checkpoint files will remain.",
                parent=window):
            return
        try:
            self.session.acquire()
            self.session.clear()
        except (ValueError, OSError) as exc:
            self.info.set(str(exc))
            return
        finally:
            self.session.release()
        self.lock_recovery(False)
        self.draft = False
        self.resume.set(False)
        self.clear_batch()
        self.status.set("Ready")
        self.info.set("Queue forgotten. Individual checkpoints are still available.")
        window.destroy()

    def clear_batch(self, *_):
        if getattr(self, "switching", False):
            return
        self.batch.clear()
        self.jobs.configure(text="Jobs")

    def open_result(self, folder):
        try:
            if not self.last_output:
                raise ValueError("Complete a live run first")
            os.startfile(self.last_output.parent if folder else self.last_output)
        except (OSError, ValueError) as exc:
            self.info.set(str(exc))

    def show_jobs(self):
        window = tk.Toplevel(self.root)
        window.title("Studio jobs")
        listing = tk.Listbox(window, width=90, height=14)
        listing.pack(fill="both", expand=True)
        for line in self.history:
            listing.insert("end", line)
        if self.source.get():
            listing.insert("end", f"Current    {self.source.get()}")
        for src, dest in (self.pending if self.control else self.batch):
            listing.insert("end", f"Queued    {src.name}   →   {dest}")
        if not self.control:
            if self.session.path.exists():
                ttk.Button(window, text="Forget saved queue",
                           command=lambda: self.forget_queue(window)).pack()
                return
            ttk.Button(window, text="Clear queued files",
                       command=lambda: (self.clear_batch(), window.destroy())).pack()

    def choose(self):
        paths = filedialog.askopenfilenames(title="Select one or more documents",
                                            filetypes=[("Office files", " ".join("*" + ext for ext in FORMATS))])
        if paths:
            self.select_files(paths)

    def select_files(self, paths):
        try:
            items = [(src, src.with_name(src.stem + "_typed" + adapter_for(src).extension))
                     for src in map(Path, paths)]
        except ValueError as exc:
            self.info.set(str(exc))
            return
        if not items:
            return
        self.draft = True
        self.source.set(str(items[0][0]))
        self.output.set(str(items[0][1]))
        self.resume.set(False)
        self.batch = items[1:]
        self.jobs.configure(text=f"Jobs ({len(items)})")
        self.info.set("Each queued copy goes beside its original. Jobs shows the queue and session history.")

    def destination(self):
        try:
            ext = adapter_for(self.source.get()).extension
        except ValueError as exc:
            self.info.set(str(exc))
            return
        path = filedialog.asksaveasfilename(defaultextension=ext, filetypes=[("Office file", "*" + ext)])
        if path:
            self.output.set(path)

    def options(self):
        profile, speed, typo, seed, fatigue, chance, early, delay = [v.get() for v in self.values.values()]
        return Options(profile, float(speed), float(typo)/100, int(seed),
                       Personality(float(fatigue)/100, float(chance)/100, int(delay), float(early)/100,
                                   review_chance=.04 if self.review.get() else 0))

    def save(self):
        try:
            self.options()
            name = self.name.get().strip()
            if not name:
                raise ValueError("Enter a preset name")
            self.presets[name] = {k: v.get() for k,v in self.values.items()}
            self.presets[name]["review"] = self.review.get()
            self.preset_file.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.TemporaryDirectory(dir=self.preset_file.parent) as staging:
                candidate = Path(staging) / "presets.json"
                candidate.write_text(json.dumps(self.presets, indent=2), encoding="utf-8")
                os.replace(candidate, self.preset_file)
            self.name.configure(values=sorted(self.presets))
            self.status.set("Preset saved")
        except (ValueError, OSError) as exc:
            self.info.set(str(exc))

    def load(self, event):
        self.review.set(self.presets[self.name.get()].get("review", True))
        for key, value in self.presets[self.name.get()].items():
            if key in self.values:
                self.values[key].set(value)

    def start(self, dry, continuing=False):
        if self.control:
            return
        try:
            options = self.options()
            if not self.source.get() or not self.output.get():
                raise ValueError("Select an original and a new output path")
            items = [(Path(self.source.get()), Path(self.output.get())), *self.batch]
            if len(items) > 1 and self.resume.get() and not continuing:
                raise ValueError("Resume one file at a time")
            if len({out.resolve() for _, out in items}) != len(items):
                raise ValueError("Two documents have the same output path")
            if len({out.with_suffix(".atstate").resolve() for _, out in items}) != len(items):
                raise ValueError("Two jobs share a recovery path. Choose different output names.")
            for src, out in items:
                if (not src.is_file() or out.exists() or not out.parent.is_dir()
                        or out.suffix.lower() != adapter_for(src).extension):
                    raise ValueError(f"Check original and destination for {src.name}")
                if (not self.resume.get() or out != items[0][1]) and out.with_suffix(".atstate").exists():
                    raise ValueError(f"Recovery file found for {src.name}. Resume it or change destination.")
            if not dry and not continuing:
                self.session.acquire()
                if self.session.path.exists():
                    raise ValueError("Resume or forget the saved queue in Jobs first.")
                self.session.begin(items, {k: v.get() for k,v in self.values.items()},
                                   self.review.get(), self.name.get(), self.resume.get())
        except (ValueError, OSError) as exc:
            self.session.release()
            self.info.set(str(exc))
            return
        self.pending = list(self.batch)
        if not dry:
            self.draft = False
        self.original_pair = items[0]
        self.original_resume = self.resume.get()
        self.dry = dry
        self.settings = options
        self.launch()

    def launch(self):
        self.control = Control()
        if not self.dry:
            self.control.session = self.session
        for widget in self.inputs:
            widget.state(["disabled"])
        self.pause.configure(state="normal", text="Pause")
        self.stop.configure(state="normal")
        self.status.set("Verifying a dry run" if self.dry else "Typing in the background")
        self.bar["value"] = 0
        self.info.set("Preparing the document…")
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.configure(state="disabled")
        threading.Thread(target=worker, args=(self.events, self.control, Path(self.source.get()),
                         Path(self.output.get()), self.settings, self.dry, self.resume.get()), daemon=True).start()

    def toggle(self):
        if self.control.paused.is_set():
            self.control.paused.clear()
            self.pause.configure(text="Pause")
            self.status.set("Running")
        else:
            self.control.paused.set()
            self.pause.configure(text="Resume")
            self.status.set("Paused")

    def cancel(self):
        self.control.stopped.set()
        self.status.set("Stopping…")

    def close(self):
        if self.control:
            self.closing = True
            self.cancel()
        else:
            if self.draft and self.source.get() and self.output.get() and not self.session.path.exists():
                try:
                    self.options()
                    self.session.acquire()
                    if self.session.path.exists():
                        self.root.destroy()
                        return
                    self.session.begin([(Path(self.source.get()), Path(self.output.get())), *self.batch],
                                       {k: v.get() for k,v in self.values.items()},
                                       self.review.get(), self.name.get(), self.resume.get(), draft=True)
                except (ValueError, OSError):
                    # An unstarted draft should not prevent closing the window.
                    pass
                finally:
                    self.session.release()
            self.root.destroy()

    def poll(self):
        while not self.events.empty():
            kind, *data = self.events.get_nowait()
            if kind == "phase":
                self.status.set(data[0])
                continue
            if kind == "progress":
                if not self.control.paused.is_set() and not self.control.stopped.is_set():
                    self.status.set("Running")
                value, info, text = data
                self.bar["value"] = value
                self.info.set(info)
            else:
                self.status.set(data[0])
                self.info.set(data[1])
                stopped = self.control.stopped.is_set()
                self.control = None
                self.history.append(f"{time.strftime('%H:%M:%S')}    {data[0]}    {self.source.get()}")
                if kind == "done" and not self.dry:
                    self.last_output = Path(self.output.get()).resolve()
                    for button in self.results:
                        button.state(['!disabled'])
                if kind == "done" and self.pending and not stopped:
                    src, dest = self.pending.pop(0)
                    self.resume.set(False)
                    self.switching = True
                    self.source.set(str(src))
                    self.switching = False
                    self.output.set(str(dest))
                    self.jobs.configure(text=f"Jobs ({len(self.pending)+1})")
                    self.launch()
                    continue
                if self.dry:
                    self.switching = True
                    self.source.set(str(self.original_pair[0]))
                    self.output.set(str(self.original_pair[1]))
                    self.switching = False
                    self.resume.set(self.original_resume)
                    self.jobs.configure(text=f"Jobs ({len(self.batch)+1})")
                else:
                    self.batch = self.pending[:]
                for widget in self.inputs:
                    widget.state(["!disabled"])
                self.pause.configure(state="disabled")
                self.stop.configure(state="disabled")
                if not self.dry:
                    if kind == "done" and not self.pending:
                        try:
                            self.session.clear()
                        except OSError as exc:
                            self.info.set(f"Saved, but could not remove queue record. {exc}")
                        self.resume.set(False)
                        self.lock_recovery(False)
                    else:
                        self.lock_recovery(True)
                    self.session.release()
                if self.closing:
                    self.root.destroy()
                    return
                if kind == "error":
                    continue
                self.bar["value"] = 1
                text = data[2]
            self.preview.configure(state="normal")
            self.preview.delete("1.0", "end")
            self.preview.insert("end", text)
            self.preview.see("end" if kind == "progress" else "1.0")
            self.preview.configure(state="disabled")
        self.root.after(75, self.poll)


def check_files(files):
    """Validate inputs with the same worker as the Dry run button."""
    if not files:
        return 2
    with tempfile.TemporaryDirectory() as directory:
        for src in files:
            try:
                target = Path(directory) / ("result" + adapter_for(src).extension)
            except ValueError:
                return 2
            events = queue.Queue()
            worker(events, Control(), src, target, Options(personality=Personality()), True, False)
            if events.queue[-1][0] != "done":
                return 1
    return 0


def main(files=()):
    root = tk.Tk()
    ui = Studio(root)
    if files and not ui.session.path.exists():
        ui.select_files(files)
    root.mainloop()


if __name__ == "__main__":
    main()
