import json
import os
from pathlib import Path
import subprocess
import sys

import pytest
from docx import Document

from autotype.background import Package
from autotype.session import Session


def test_draft_invalid_drop_and_lost_checkpoint(tmp_path):
    for mode in ("save", "restore"):
        subprocess.run([sys.executable, "-c", DRAFT_PROCESS, mode, str(tmp_path)],
                       timeout=30, check=True)


DRAFT_PROCESS = """
import sys
from pathlib import Path
from docx import Document

def launch(tmp_path):
    from tkinter import Tk
    from autotype.gui import Studio
    path = tmp_path / "one.docx"
    Document().save(path)
    root = Tk()
    root.withdraw()
    ui = Studio(root)
    if sys.argv[1] == "save":
        ui.select_files([path])
        ui.select_files([tmp_path / "unknown.zzz"])
        assert ui.source.get() == str(path)
        ui.close()
        return
    try:
        assert ui.draft and not ui.session.path.exists()
        assert ui.start_button.cget("text") == "Start typing"
        import time
        broken = tmp_path / "bad.docx"
        broken.write_bytes(b"invalid")
        ui.select_files([path, broken])
        queued = list(ui.batch)
        ui.start(True)
        while ui.control:
            root.update()
            time.sleep(.01)
        assert ui.status.get() == "Check your settings or file"
        assert ui.source.get() == str(path) and ui.batch == queued
        assert not ui.session.path.exists()
        ui.session.begin([(path, tmp_path / "out.docx")],
                         {k: v.get() for k,v in ui.values.items()}, True, "", False)
        ui.session.started()
        assert not ui.restore_queue()
        assert "checkpoint" in ui.status.get()
        assert ui.start_button.cget("text") != "Resume"
    finally:
        root.destroy()

launch(Path(sys.argv[2]))
"""


# Each run owns a distinct Tk interpreter and an isolated application-data directory.
PROCESS = """
import json, os, sys, time
from pathlib import Path
import tkinter as tk
from autotype.gui import Studio

base = Path(os.environ["APPDATA"])
mode = sys.argv[1]
root = tk.Tk()
root.withdraw()
ui = Studio(root)
first = base / "custom.docx"
second = base / "b_typed.docx"
checkpoint = second.with_suffix(".atstate")
if mode == "resume":
    assert ui.start_button.cget("text") == "Resume"
    assert ui.source.get() == str(base / "b.docx")
    assert ui.output.get() == str(second)
    assert ui.last_output == first
    assert ui.batch == [(base / "c.docx", base / "c_typed.docx")]
    assert ui.name.get() == "Recovery demo" and not ui.review.get()
    assert ui.options().speed == 1000 and ui.options().seed == 93
    assert ui.options().typo_rate == .02
    assert 0 < ui.bar["value"] < 1
    stamp = first.stat().st_mtime_ns
    ui.start_button.invoke()
    assert ui.control
else:
    ui.select_files([base / (n + ".docx") for n in "abc"])
    ui.output.set(str(first))
    ui.name.set("Recovery demo")
    ui.review.set(False)
    for key, value in [("Speed (WPM)", "1000"), ("Seed", "93"), ("Typo rate (%)", "2"),
                       ("Break chance (%)", "0")]:
        ui.values[key].set(value)
    ui.start_button.invoke()
deadline = time.monotonic() + 45
while ui.control and time.monotonic() < deadline:
    root.update()
    time.sleep(.015)
    if mode != "resume" and checkpoint.exists() and json.loads(checkpoint.read_text())["completed"]:
        ui.toggle()
        if mode == "crash":
            os._exit(42)
        ui.close()
        while ui.control:
            root.update()
            time.sleep(.015)
        assert checkpoint.exists() and not second.exists()
        sys.exit(0)
assert mode == "resume" and not ui.control
assert first.stat().st_mtime_ns == stamp
assert not checkpoint.exists() and not ui.session.path.exists()
assert len(ui.history) == 3
ui.close()
"""


@pytest.mark.parametrize("stop", ["close", "crash"])
def test_queue_across_processes(tmp_path, stop):
    if os.name != "nt" and not os.environ.get("DISPLAY"):
        pytest.skip("Requires a Tk display")
    for name in "abc":
        doc = Document()
        doc.add_paragraph(name)
        if name == "b":
            doc.add_paragraph("Resume this unfinished paragraph.")
        doc.save(tmp_path / f"{name}.docx")
    for mode in (stop, "resume"):
        run = subprocess.run([sys.executable, "-B", "-c", PROCESS, mode],
                             cwd=Path(__file__).resolve().parents[1],
                             env=dict(os.environ, APPDATA=str(tmp_path)), timeout=60)
        assert run.returncode == (42 if mode == "crash" else 0)
    for src, dest in zip("abc", ["custom", "b_typed", "c_typed"], strict=True):
        Package(tmp_path / f"{src}.docx").verify(tmp_path / f"{dest}.docx")
    assert not list(tmp_path.glob("*.atstate"))
    assert not (tmp_path / "AutoTyper/studio-queue.json").exists()


def test_crash_between_publication_and_cursor_update(tmp_path):
    target = tmp_path / "out.docx"
    journal = Session(tmp_path / "queue.json")
    journal.begin([(tmp_path / "in.docx", target)], {}, False, "", False)
    temp = tmp_path / "candidate"
    temp.write_bytes(b"verified")
    journal.publishing(temp)
    target.write_bytes(b"different")
    assert Session(journal.path).load()["index"] == 0
    target.write_bytes(temp.read_bytes())
    assert Session(journal.path).load()["index"] == 1
    assert json.loads(journal.path.read_text())["index"] == 1


def test_only_one_window_can_run_a_queue(tmp_path):
    first, second = Session(tmp_path / "queue.json"), Session(tmp_path / "queue.json")
    first.acquire()
    try:
        with pytest.raises(ValueError, match="Another Studio"):
            second.acquire()
    finally:
        first.release()
    second.acquire()
    second.release()
