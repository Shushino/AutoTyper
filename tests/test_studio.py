import queue
import threading
import time

from docx import Document

from autotype.background import Options
from autotype.gui import Control, worker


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


def test_worker_dry_creates_nothing(tmp_path):
    path = tmp_path / "test.docx"
    doc = Document()
    doc.add_paragraph("Review")
    doc.save(path)
    events = queue.Queue()
    worker(events, Control(), path, tmp_path / "copy.docx", Options(), True, False)
    assert list(tmp_path.iterdir()) == [path]
    assert list(events.queue)[-1][1] == "Dry run verified"
