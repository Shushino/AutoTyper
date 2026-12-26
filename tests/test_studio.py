import queue
import threading
import time

from docx import Document

from autotype.background import Options
from autotype.gui import Control, worker


def test_windowless_check(tmp_path):
    from autotype.gui import check_files
    path = tmp_path / "demo.docx"
    assert check_files([]) == 2
    assert check_files([path]) == 1
    Document().save(path)
    assert check_files([path]) == 0
    assert list(tmp_path.iterdir()) == [path]


def test_worker_controls_and_resume(tmp_path):
    path = tmp_path / "in.docx"
    dest = tmp_path / "typed.docx"
    doc = Document()
    doc.add_paragraph("Hello")
    doc.add_paragraph("there")
    doc.save(path)
    events = queue.Queue()
    control = Control()
    control.paused.set()
    options = Options(speed=600)
    t = threading.Thread(target=worker, args=(events, control, path, dest, options, False, False))
    t.start()
    try:
        assert events.empty()
        control.paused.clear()
        assert events.get(timeout=5)[0] == "progress"
        control.paused.set()
        time.sleep(.12)
        assert not dest.exists()
    finally:
        control.stopped.set()
        t.join(5)
    assert not t.is_alive()
    assert not dest.exists()
    assert dest.with_suffix(".atstate").is_file()
    worker(events, Control(), path, dest, options, False, True)
    assert [p.text for p in Document(dest).paragraphs] == ["Hello", "there"]
    assert not dest.with_suffix(".atstate").exists()


def test_worker_dry_creates_nothing(tmp_path):
    path = tmp_path / "test.docx"
    doc = Document()
    doc.add_paragraph("Review")
    doc.save(path)
    events = queue.Queue()
    worker(events, Control(), path, tmp_path / "copy.docx", Options(), True, False)
    assert list(tmp_path.iterdir()) == [path]
    assert list(events.queue)[-1][1] == "Dry run verified"


def test_preflight_and_stop_during_verification(tmp_path, monkeypatch):
    from autotype.background import Package
    src, dest = tmp_path / "in.docx", tmp_path / "out.docx"
    Document().save(src)
    events, control = queue.Queue(), Control()
    worker(events, control, src, src, Options(), True, False)
    assert events.get()[0] == "error"
    monkeypatch.setattr(Package, "verify", lambda self, path: control.stopped.set())
    worker(events, control, src, dest, Options(), False, False)
    assert list(events.queue)[-1][1] == "Stopped"
    assert not dest.exists() and dest.with_suffix(".atstate").exists()


def test_studio_queue_roundtrip(tmp_path, monkeypatch):
    import tkinter as tk
    import pytest
    from autotype.gui import Studio

    monkeypatch.setenv("APPDATA", str(tmp_path))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("Tk display unavailable")
    root.withdraw()
    try:
        studio = Studio(root)
        paths = [tmp_path / f"{i}.docx" for i in range(2)]
        for src in paths:
            doc = Document()
            doc.add_paragraph("Hi")
            doc.save(src)
        studio.select_files(paths)
        studio.batch = [(paths[1], tmp_path / "0_typed.xlsx")]
        studio.start(True)
        assert "recovery path" in studio.info.get() and not studio.control
        studio.select_files(paths)
        studio.values["Speed (WPM)"].set("1000")
        studio.values["Break chance (%)"].set("0")
        studio.review.set(False)
        for dry in (True, False):
            studio.start(dry)
            limit = time.monotonic() + 10
            while studio.control and time.monotonic() < limit:
                root.update()
                time.sleep(.01)
            assert not studio.control
            assert len(list(tmp_path.glob("*_typed.docx"))) == (0 if dry else 2)
        assert len(studio.history) == 4
        assert not list(tmp_path.glob("*.atstate"))
    finally:
        root.destroy()
