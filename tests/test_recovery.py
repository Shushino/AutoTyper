import json
import pytest
from autotype.background import Package, Options, Checkpoint
from tests.test_background import fixture


def test_resume_and_dry_verification(tmp_path):
    src = fixture(tmp_path / "test.docx")
    state = Checkpoint(tmp_path / "test.atstate")
    opts = Options(typo_rate=.1)
    interrupted = Package(src)
    def stop(result, text, total):
        if result.completed >= 2:
            raise InterruptedError
    with pytest.raises(InterruptedError):
        interrupted.play(opts, wait=None, update=stop, checkpoint=state)
    raw = state.path.read_bytes()
    assert json.loads(raw)["completed"] == 2
    assert b"typing testing" not in raw
    with pytest.raises(ValueError, match="changed"):
        Package(src).play(Options(), wait=None, checkpoint=state, resume=True)
    Package(src).play(opts, wait=None, checkpoint=state, resume=True, dry=True)
    assert raw == state.path.read_bytes()
    job = Package(src)
    seen = []
    resumed = job.play(opts, wait=None, checkpoint=state, resume=True,
                       update=lambda r,t,n: seen.append(r.completed))
    assert min(seen) == 2
    assert resumed == Package(src).play(opts, wait=None)
    job.save(tmp_path / "complete.docx")
    assert json.loads(state.path.read_bytes())["completed"] == len(job.runs)
    state.path.write_text(json.dumps(dict(json.loads(raw), prefix="tampered")))
    with pytest.raises(ValueError, match="prefix"):
        Package(src).play(opts, wait=None, checkpoint=state, resume=True)


def test_checkpoint_collision(tmp_path):
    path = tmp_path / "existing.atstate"
    path.write_text("existing")
    with pytest.raises(FileExistsError):
        Package(fixture(tmp_path / "test.docx")).play(Options(), wait=None, checkpoint=Checkpoint(path))
    assert path.read_text() == "existing"
