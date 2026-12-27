import pytest

from autotype.actions import TypeText
from autotype.controller import RunController, RunState
from autotype.executors import MockExecutor, WindowsExecutor


def test_pause_on_exhaustion():
    controller = RunController(MockExecutor())

    def actions():
        yield TypeText("end")
        controller.request_pause()

    assert controller.run(actions(), 0).state == RunState.IDLE
    assert controller._run_gate.is_set()


def test_stop_wins_concurrent_pause():
    import threading
    from concurrent.futures import ThreadPoolExecutor
    controller = RunController(MockExecutor())
    barrier = threading.Barrier(3)

    def issue(command):
        barrier.wait(timeout=3)
        command()

    def actions():
        with ThreadPoolExecutor(max_workers=2) as pool:
            pause = pool.submit(issue, controller.toggle_pause)
            stop = pool.submit(issue, controller.request_stop)
            barrier.wait(timeout=3)
            pause.result()
            stop.result()
        yield TypeText("never sent")

    result = controller.run(actions(), 0)
    assert result.state == RunState.STOPPED and result.characters_typed == 0
    assert controller._run_gate.is_set()


def test_keyboard_window_change(monkeypatch):
    from autotype import focus

    class Windows:
        handle = 2**34

        def GetForegroundWindow(self):
            return self.handle

        def GetWindowThreadProcessId(self, hwnd, pid):
            pid._obj.value = 123
            return 1

    windows = Windows()
    monkeypatch.setattr(focus, "_apis", lambda: (windows, None))
    guard = focus.KeyboardGuard()
    guard.check()
    windows.handle += 1
    with pytest.raises(focus.FocusError):
        guard.check()


@pytest.mark.parametrize("failure", range(1, 7))
def test_partial_chord(monkeypatch, failure):
    keys = []

    def send(self, kind, key, scan, flags):
        keys.append((key, flags))
        if len(keys) == failure:
            raise OSError("failed")

    monkeypatch.setattr(WindowsExecutor, "_send_input", send)
    with pytest.raises(OSError):
        WindowsExecutor().press_key("CTRL+SHIFT+B")
    for key, flags in keys[:min(failure-1, 2)]:
        assert (key, 2) in keys


def test_unicode_positions():
    from autotype.hybrid_word import _align_word_text, HybridRunLease
    lease = HybridRunLease(object(), "test", 0, 3, "A😀B")
    assert lease.logical_offset == 2
    assert _align_word_text("A😀B", "A😀B", 0).boundaries == [0, 1, 3, 4]


def test_no_image_relationships(tmp_path):
    from zipfile import ZipFile
    from autotype.hybrid_input import _ImageCatalog
    path = tmp_path / "small.docx"
    with ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", "<body/>")
    assert not _ImageCatalog(path).parts


def test_cleanup_retains_original_error():
    from autotype.office_legacy import cleanup
    called = []
    with pytest.raises(ValueError, match="original"):
        with cleanup() as defer:
            defer(called.append, True)
            defer(int, None)
            raise ValueError("original")
    assert called
