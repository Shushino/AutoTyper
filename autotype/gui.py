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
from .behaviour.profiles import PROFILES
from .hybrid_timing import Personality


class Control:
    def __init__(self):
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
        job = Package(source)
        if not dry and (output.exists() or output.suffix.lower() != ".docx" or not output.parent.is_dir()):
            raise ValueError("Choose a new DOCX in an existing folder")
        checkpoint = Checkpoint(output.with_suffix(".atstate"))
        if not dry and not resume and checkpoint.path.exists():
            raise ValueError("Checkpoint exists. Select Resume checkpoint or choose another output.")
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
            if not dry:
                status += f"    ·    {12*speed:.1f} WPM    ·    {eta/60:.1f} min left"
            events.put(("progress", done / max(total, 1), status, ("".join(history) + text)[-1500:]))

        result = job.play(options, wait=None if dry else control.wait, update=update, dry=dry,
                          checkpoint=checkpoint, resume=resume)
        control.wait(0)
        if dry:
            with tempfile.TemporaryDirectory() as folder:
                job.save(Path(folder) / "verified.docx")
            status = "Dry run verified"
        else:
            job.save(output)
            status = "Saved and verified"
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
        root.title("AutoTyper Studio")
        root.minsize(800, 660)
        root.geometry("920x735")
        root.configure(bg="#f2f5f9")
        style = ttk.Style(root)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), foreground="#192f46", background="#f2f5f9")
        style.configure("TEntry", padding=5, fieldbackground="white")
        style.configure("TButton", padding=(12, 7), background="#e1e9f1", borderwidth=0)
        style.configure("Primary.TButton", foreground="white", background="#006b61")
        style.map("Primary.TButton", background=[("active", "#00534b"), ("disabled", "#879ca5")])
        style.configure("TProgressbar", background="#008578", troughcolor="#dbe5ee", thickness=9)
        wrap = ttk.Frame(root, padding=(24, 16))
        wrap.pack(fill="both", expand=True)
        wrap.columnconfigure(0, weight=1)
        ttk.Label(wrap, text="AutoTyper Studio", font=("Segoe UI Semibold", 21)).grid(sticky="w")
        ttk.Label(wrap, text="BACKGROUND    /    Your keyboard stays free. Legacy DOC requires Microsoft Word.",
                  foreground="#006b61").grid(sticky="w", pady=(0, 12))
        files = ttk.Frame(wrap)
        files.grid(sticky="ew")
        files.columnconfigure(1, weight=1)
        self.inputs = []
        self.source, self.output = tk.StringVar(), tk.StringVar()
        for i, (name, var, command) in enumerate([("Original", self.source, self.choose),
                                                ("New copy", self.output, self.destination)]):
            ttk.Label(files, text=name, width=11).grid(row=i, column=0, sticky="w")
            entry = ttk.Entry(files, textvariable=var)
            entry.grid(row=i, column=1, sticky="ew", pady=3)
            button = ttk.Button(files, text="Browse", command=command)
            button.grid(row=i, column=2, padx=(8, 0))
            self.inputs.extend([entry, button])
        options = ttk.Frame(wrap)
        options.grid(sticky="ew", pady=12)
        self.values = {}
        fields = [("Profile", "natural"), ("Speed (WPM)", "55"), ("Typo rate (%)", "3.5"), ("Seed", "42"),
                  ("Fatigue (%)", "20"), ("Break chance (%)", "1.2"), ("Early fixes (%)", "65"), ("Delay (words)", "7")]
        for i, (label, default) in enumerate(fields):
            r, c = divmod(i, 4)
            options.columnconfigure(c, weight=1, uniform="field")
            var = self.values[label] = tk.StringVar(value=default)
            ttk.Label(options, text=label).grid(row=2*r, column=c, sticky="w")
            widget = ttk.Entry(options, textvariable=var, width=10) if i else ttk.Combobox(
                options, textvariable=var, values=list(PROFILES), state="readonly", width=10)
            widget.grid(row=2*r+1, column=c, sticky="ew", padx=(0, 9), pady=(2, 5))
            self.inputs.append(widget)
        presets = ttk.Frame(wrap)
        presets.grid(sticky="ew")
        self.preset_file = Path(os.getenv("APPDATA", Path.home())) / "AutoTyper" / "studio-presets.json"
        try:
            self.presets = json.loads(self.preset_file.read_text(encoding="utf-8"))
            if not isinstance(self.presets, dict):
                self.presets = {}
        except (OSError, ValueError):
            self.presets = {}
        self.name = ttk.Combobox(presets, values=sorted(self.presets), width=19)
        self.name.set("My profile")
        self.name.pack(side="left")
        self.name.bind("<<ComboboxSelected>>", self.load)
        save = ttk.Button(presets, text="Save preset", command=self.save)
        save.pack(side="left", padx=8)
        self.resume = tk.BooleanVar()
        resume = ttk.Checkbutton(presets, text="Resume checkpoint", variable=self.resume)
        resume.pack(side="right")
        self.inputs.extend([self.name, save, resume])
        self.status = tk.StringVar(value="Choose a DOCX or DOC for a dry run")
        self.info = tk.StringVar(value="Live runs save recovery progress beside the new copy.")
        ttk.Label(wrap, textvariable=self.status, font=("Segoe UI Semibold", 13)).grid(sticky="w", pady=(12, 4))
        self.bar = ttk.Progressbar(wrap, maximum=1)
        self.bar.grid(sticky="ew")
        ttk.Label(wrap, textvariable=self.info, wraplength=740).grid(sticky="w", pady=(5, 10))
        self.preview = tk.Text(wrap, font=("Segoe UI", 11), wrap="word", padx=14, pady=10,
                               height=5, state="disabled", relief="flat", foreground="#19334c")
        self.preview.grid(sticky="nsew")
        wrap.rowconfigure(int(self.preview.grid_info()["row"]), weight=1)
        actions = ttk.Frame(wrap)
        actions.grid(sticky="ew", pady=(12, 0))
        for text, command, primary in [("Dry run", lambda: self.start(True), False),
                                        ("Start typing", lambda: self.start(False), True)]:
            btn = ttk.Button(actions, text=text, command=command, style="Primary.TButton" if primary else "TButton")
            btn.pack(side="left", padx=(0, 8))
            self.inputs.append(btn)
        self.stop = ttk.Button(actions, text="Stop", command=self.cancel, state="disabled")
        self.stop.pack(side="right")
        self.pause = ttk.Button(actions, text="Pause", command=self.toggle, state="disabled")
        self.pause.pack(side="right", padx=8)
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(75, self.poll)

    def choose(self):
        path = filedialog.askopenfilename(filetypes=[("Word document", "*.docx *.doc")])
        if path:
            self.source.set(path)
            src = Path(path)
            self.output.set(str(src.with_name(src.stem + "_typed.docx")))
            self.resume.set(False)

    def destination(self):
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word document", "*.docx")])
        if path:
            self.output.set(path)

    def options(self):
        profile, speed, typo, seed, fatigue, chance, early, delay = [v.get() for v in self.values.values()]
        return Options(profile, float(speed), float(typo)/100, int(seed),
                       Personality(float(fatigue)/100, float(chance)/100, int(delay), float(early)/100))

    def save(self):
        try:
            self.options()
            name = self.name.get().strip()
            if not name:
                raise ValueError("Enter a preset name")
            self.presets[name] = {k: v.get() for k,v in self.values.items()}
            self.preset_file.parent.mkdir(parents=True, exist_ok=True)
            self.preset_file.write_text(json.dumps(self.presets, indent=2), encoding="utf-8")
            self.name.configure(values=sorted(self.presets))
            self.status.set("Preset saved")
        except (ValueError, OSError) as exc:
            self.info.set(str(exc))

    def load(self, event):
        for key, value in self.presets[self.name.get()].items():
            if key in self.values:
                self.values[key].set(value)

    def start(self, dry):
        if self.control:
            return
        try:
            options = self.options()
            if not self.source.get() or not self.output.get():
                raise ValueError("Select an original and a new output path")
        except ValueError as exc:
            self.info.set(str(exc))
            return
        self.control = Control()
        for widget in self.inputs:
            widget.state(["disabled"])
        self.pause.configure(state="normal", text="Pause")
        self.stop.configure(state="normal")
        self.status.set("Verifying a dry run" if dry else "Typing in the background")
        self.bar["value"] = 0
        self.info.set("Preparing the document…")
        threading.Thread(target=worker, args=(self.events, self.control, Path(self.source.get()),
                         Path(self.output.get()), options, dry, self.resume.get()), daemon=True).start()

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
            self.root.destroy()

    def poll(self):
        while not self.events.empty():
            kind, *data = self.events.get_nowait()
            if kind == "progress":
                value, info, text = data
                self.bar["value"] = value
                self.info.set(info)
            else:
                self.status.set(data[0])
                self.info.set(data[1])
                self.control = None
                for widget in self.inputs:
                    widget.state(["!disabled"])
                self.pause.configure(state="disabled")
                self.stop.configure(state="disabled")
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


def main():
    root = tk.Tk()
    Studio(root)
    root.mainloop()


if __name__ == "__main__":
    main()
