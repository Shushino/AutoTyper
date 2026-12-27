"""Studio window layout. The controller owns playback and the job queue."""
import tkinter as tk
from tkinter import ttk
from pathlib import Path

from .behaviour.profiles import PROFILES


def build(ui, root):
    navy, white, accent, pale = "#172941", "#ffffff", "#006b60", "#eff4f7"
    root.title("AutoTyper Studio")
    root.geometry("1060x720")
    root.minsize(860, 640)
    root.configure(bg=pale)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", font=("Segoe UI", 10), background=white, foreground=navy)
    style.configure("TEntry", padding=6, bordercolor="#ccd7df", fieldbackground=white)
    style.configure("TCombobox", padding=5, arrowsize=13)
    style.configure("TButton", padding=(10, 7), borderwidth=0, background="#e6edf3")
    style.map("TButton", background=[("active", "#d3e1ea")])
    style.configure("Primary.TButton", foreground=white, background=accent, font=("Segoe UI Semibold", 10))
    style.map("Primary.TButton", background=[("disabled", "#8da8a8"), ("active", "#005349")])
    style.configure("TProgressbar", thickness=9, background="#009981", troughcolor="#e4edf0",
                    borderwidth=0)
    style.configure("TCheckbutton", padding=3)
    ui.inputs = []

    def label(parent, text, size=10, color=navy, bold=False, **kw):
        return tk.Label(parent, text=text, font=("Segoe UI Semibold" if bold else "Segoe UI", size),
                        fg=color, bg=parent["bg"], anchor="w", justify="left", **kw)

    def button(parent, text, command, primary=False):
        b = ttk.Button(parent, text=text, command=command,
                       style="Primary.TButton" if primary else "TButton")
        ui.inputs.append(b)
        return b

    header = tk.Frame(root, bg=navy, padx=22, pady=13)
    header.pack(fill="x")
    tk.Label(header, text="A", font=("Segoe UI", 15, "bold"), bg="#79e1c5", fg=navy, width=3).pack(side="left")
    label(header, "AutoTyper Studio", 17, white, True).pack(side="left", padx=12)
    ui.jobs = ttk.Button(header, text="Jobs", command=ui.show_jobs)
    ui.jobs.pack(side="right")
    label(header, "●   Background mode", 10, "#79e1c5", True).pack(side="right", padx=18)

    main = tk.Frame(root, bg=pale, padx=18, pady=16)
    main.pack(fill="both", expand=True)
    main.columnconfigure(0, weight=1)
    main.rowconfigure(1, weight=1)
    files = tk.Frame(main, bg=white, padx=18, pady=14)
    files.grid(row=0, column=0, sticky="ew")
    files.columnconfigure(0, weight=1)
    ui.source, ui.output = tk.StringVar(), tk.StringVar()
    label(files, "Documents", 14, bold=True).grid(row=0, column=0, sticky="w")
    badge = label(files, "Word   /   PowerPoint   /   Excel", 9, accent, True)
    badge.grid(row=0, column=0, columnspan=2, sticky="e")
    for i, (name, var, cmd, caption) in enumerate([
            ("Original", ui.source, ui.choose, "Browse…"),
            ("New copy", ui.output, ui.destination, "Save as…")]):
        label(files, name, 9).grid(row=2*i+1, column=0, sticky="w", pady=(6, 2))
        entry = ttk.Entry(files, textvariable=var, width=15)
        entry.grid(row=2*i+2, column=0, sticky="ew")
        button(files, caption, cmd).grid(row=2*i+2, column=1, padx=(8, 0))
        ui.inputs.append(entry)
        var.trace_add("write", lambda *_, field=entry: field.after_idle(field.xview_moveto, 1))

    panel = tk.Frame(main, bg=white, padx=17, pady=14)
    panel.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=(14, 0))
    label(panel, "Typing behaviour", 14, bold=True).pack(fill="x")
    label(panel, "Preset", 9).pack(fill="x", pady=(10, 2))
    presets = tk.Frame(panel, bg=white)
    presets.pack(fill="x")
    ui.name = ttk.Combobox(presets, values=sorted(ui.presets), width=16)
    ui.name.set("My profile")
    ui.name.pack(side="left", fill="x", expand=True)
    ui.name.bind("<<ComboboxSelected>>", ui.load)
    ui.inputs.append(ui.name)
    button(presets, "Save", ui.save).pack(side="right", padx=(8, 0))
    options = tk.Frame(panel, bg=white)
    options.pack(fill="x", pady=10)
    ui.values = {}
    fields = [("Profile", "natural"), ("Speed (WPM)", "55"), ("Typo rate (%)", "3.5"), ("Seed", "42"),
              ("Fatigue (%)", "20"), ("Break chance (%)", "1.2"), ("Early fixes (%)", "65"), ("Delay (words)", "7")]
    for i, (name, value) in enumerate(fields):
        r, col = divmod(i, 2)
        options.columnconfigure(col, weight=1, uniform="field")
        var = ui.values[name] = tk.StringVar(value=value)
        pad = (0, 6) if not col else (6, 0)
        label(options, name, 9).grid(row=2*r, column=col, sticky="w", pady=(7, 2), padx=pad)
        entry = ttk.Entry(options, textvariable=var, width=11) if i else ttk.Combobox(
            options, textvariable=var, values=list(PROFILES), state="readonly", width=11)
        entry.grid(row=2*r+1, column=col, sticky="ew", padx=pad)
        ui.inputs.append(entry)
    ui.review, ui.resume = tk.BooleanVar(value=True), tk.BooleanVar()
    for name, var in [("Review pauses", ui.review), ("Resume checkpoint", ui.resume)]:
        toggle = ttk.Checkbutton(panel, text=name, variable=var)
        toggle.pack(anchor="w")
        ui.inputs.append(toggle)
    label(panel, "Your keyboard stays free. Legacy files require desktop Office.", 9,
          "#526579", wraplength=254).pack(side="bottom", fill="x", pady=(8, 0))

    monitor = tk.Frame(main, bg=white, padx=18, pady=14)
    monitor.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
    ui.status = tk.StringVar(value="Ready")
    ui.info = tk.StringVar(value="Choose files, then dry run to check them before typing.")
    label(monitor, "", 13, bold=True, textvariable=ui.status).pack(fill="x")
    ui.bar = ttk.Progressbar(monitor, maximum=1)
    ui.bar.pack(fill="x", pady=(9, 5))
    info = label(monitor, "", 9, "#466075", textvariable=ui.info, wraplength=445)
    info.pack(fill="x")
    monitor.bind("<Configure>", lambda event: info.configure(wraplength=max(250, event.width-42)))
    line = tk.Frame(monitor, bg=white)
    line.pack(fill="x", pady=(8, 5))
    label(line, "Text preview", 10, bold=True).pack(side="left")
    ui.results = []
    for caption, folder in [("Folder", True), ("Open copy", False)]:
        b = ttk.Button(line, text=caption, state="disabled", command=lambda f=folder: ui.open_result(f))
        b.pack(side="right", padx=(5, 0))
        ui.results.append(b)
    ui.preview = tk.Text(monitor, font=("Segoe UI", 11), wrap="word", padx=12, pady=8,
                         height=2, width=20, state="disabled", relief="flat", bg="#f4f7fa", fg=navy)
    ui.preview.pack(fill="both", expand=True)
    actions = tk.Frame(monitor, bg=white)
    actions.pack(fill="x", pady=(12, 0))
    ui.start_button = button(actions, "Start typing", ui.start_or_resume, True)
    ui.start_button.pack(side="left")
    button(actions, "Dry run", lambda: ui.start(True)).pack(side="left", padx=6)
    ui.stop = ttk.Button(actions, text="Stop", command=ui.cancel, state="disabled")
    ui.stop.pack(side="right")
    ui.pause = ttk.Button(actions, text="Pause", command=ui.toggle, state="disabled")
    ui.pause.pack(side="right", padx=6)

    def source_changed(*_):
        ui.clear_batch()
        if not ui.control and not getattr(ui, "switching", False):
            ui.draft = True
        suffix = Path(ui.source.get()).suffix.lower()
        badge.configure(text={".doc": "Word", ".ppt": "PowerPoint", ".xls": "Excel"}.get(
            suffix.removesuffix("x"), "Word   /   PowerPoint   /   Excel"))

    ui.source.trace_add("write", source_changed)
    root.protocol("WM_DELETE_WINDOW", ui.close)
    root.after(75, ui.poll)
