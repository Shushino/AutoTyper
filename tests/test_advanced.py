import pytest
from autotype.hybrid_timing import Rhythm, Personality, render_run_plan
from autotype.hybrid_corrections import HybridRunPlan, LocalCorrection, build_hybrid_run_plan
from autotype.actions import TypeText, Pause
from tests.test_hybrid_correction_coordinates import _BufferRun


def test_fatigue_repetition_and_numbers():
    state = Rhythm(Personality())
    first = state.factor("architecture")
    assert state.factor("architecture") < first
    assert state.factor("14.5%") > 1
    state.characters = 6000
    assert state.factor(" ") == 1.2
    with pytest.raises(ValueError):
        Personality(early_fix=1.2)


def test_early_fix_and_break():
    p = HybridRunPlan("test", "mouse", (LocalCorrection("mause", "mouse"),))
    actions = render_run_plan(p, "natural", 55, 4, rhythm=Rhythm(Personality(early_fix=1, break_chance=1)))
    assert "".join(a.text for a in actions if isinstance(a,TypeText)) == "maouse"
    assert any(isinstance(a,Pause) and a.seconds > 1 for a in actions)


@pytest.mark.parametrize("seed", range(10))
def test_replay(seed):
    p = build_hybrid_run_plan("architecture 35.2% keyboard typing words " * 25,
                              run_id="r", profile="natural", seed=seed, typo_rate=.1, recognition_words=12)
    actions = render_run_plan(p, "natural", 55, seed, rhythm=Rhythm(Personality()))
    buf = _BufferRun(p)
    buf.run(actions)
    assert "".join(buf.buffer) == p.intended_text
    assert buf.caret == len(p.intended_text)
