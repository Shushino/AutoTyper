from types import SimpleNamespace

import pytest

from autotype.actions import KeyPress, Pause, TypeText
from autotype.hybrid_corrections import HybridRunPlan, LocalCorrection, build_hybrid_run_plan
from autotype.hybrid_model import HybridDocumentPlan, HybridParagraph, HybridRun
from autotype.hybrid_runner import _ResumeCheckedExecutor, preview_timing, _segment_seed
from autotype.hybrid_timing import render_run_plan
from autotype.hybrid_word import HybridWordAdapter, HybridWordError, HybridRunLease


def test_skipped_body_content_is_visible_in_preview(tmp_path):
    from docx import Document
    from docx.oxml import OxmlElement
    from autotype.cli import _render_hybrid_dry_run
    from autotype.hybrid_input import load_hybrid_plan

    doc = Document()
    p = doc.add_paragraph("before")
    p._p.append(OxmlElement("m:oMath"))
    p.add_run("after")
    path = tmp_path / "equation.docx"
    doc.save(path)
    plan = load_hybrid_plan(path)
    assert "".join(run.text for run in plan.blocks[0].runs) == "beforeafter"
    output = _render_hybrid_dry_run(plan)
    assert "Image warnings: none" in output
    assert "Content warnings: equations" in output


def test_local_fix_keeps_prefix_and_paces_backspaces():
    plan = HybridRunPlan("test", "typing", (LocalCorrection("typnig", "typing"),))
    actions = render_run_plan(plan, "natural", 50, 123)
    assert [x for x in actions if isinstance(x, KeyPress)] == [KeyPress("BACKSPACE")] * 3
    assert "".join(a.text for a in actions if isinstance(a, TypeText)) == "typniging"
    for i, action in enumerate(actions):
        if isinstance(action, KeyPress):
            assert isinstance(actions[i + 1], Pause) and actions[i + 1].seconds > 0


def test_timing_is_seeded_and_context_sensitive():
    def pauses(text, seed=123, speed=55, boundary=False):
        plan = build_hybrid_run_plan(text, run_id="test", profile="precise", typo_rate=0, seed=seed)
        return [x.seconds for x in render_run_plan(plan, "precise", speed, seed, boundary=boundary)
                if isinstance(x, Pause)]

    assert pauses("3.14")[1] == pauses("3/14")[1]
    assert pauses("3. Now")[1] > pauses("3/ Now")[1]
    assert pauses("word", boundary=True)[:-1] == pauses("word")
    assert sum(pauses("word", speed=10)) > sum(pauses("word", speed=45))
    assert pauses("word word") != pauses("word word", seed=124)
    assert pauses("word word")[:4] != pauses("word word")[5:]


def test_preview_matches_rendered_run(tmp_path):
    text = "a paragraph with words and numbers 3.14 " * 40
    doc = HybridDocumentPlan(tmp_path / "x.docx", (HybridParagraph((HybridRun(text),)),))
    seconds, local, delayed = preview_timing(doc, profile="natural", wpm=55, typo_rate=.1, seed=42)
    plan = build_hybrid_run_plan(text, run_id="paragraph 1, run 1", profile="natural", typo_rate=.1,
                                 seed=_segment_seed(42, "paragraph 1", 1))
    actions = render_run_plan(plan, "natural", 55, _segment_seed(42, "paragraph 1:timing", 1), boundary=True)
    assert seconds == pytest.approx(sum(a.seconds for a in actions if isinstance(a, Pause)))
    assert local == sum(isinstance(e, LocalCorrection) for e in plan.events) > 0
    assert delayed == sum(getattr(a, "phase", "") == "delete" for a in actions) > 0


def test_strict_path_checks_focus_before_every_send():
    sent = []
    def lost_focus():
        raise HybridWordError("lost focus")

    executor = _ResumeCheckedExecutor(SimpleNamespace(type_text=sent.append, press_key=sent.append),
                                      SimpleNamespace(), None, None, {"required": False},
                                      object(), None, lost_focus, batch=False)
    with pytest.raises(HybridWordError, match="lost focus"):
        executor.type_text("x")
    with pytest.raises(HybridWordError, match="lost focus"):
        executor.press_key("BACKSPACE")
    assert not sent


def test_trailing_backspace_rejects_changed_selection_or_text():
    doc = SimpleNamespace(ReadOnly=False, ProtectionType=-1, Range=lambda a, b: SimpleNamespace(Text="y"))
    sel = SimpleNamespace(Start=0, End=1, Document=doc, StoryType=1)
    context = SimpleNamespace(application=SimpleNamespace(Selection=sel), document=doc)
    lease = HybridRunLease(doc, "test", 0, 1, "x")
    adapter = HybridWordAdapter()
    with pytest.raises(HybridWordError, match="selection"):
        adapter.check_trailing_backspace(context, lease)
    sel.Start = 1
    with pytest.raises(HybridWordError, match="changed"):
        adapter.check_trailing_backspace(context, lease)


def test_wait_for_word_to_consume_deletion(monkeypatch):
    adapter = HybridWordAdapter()
    positions = iter([(3, 6), (3, 6), (3, 3)])
    def selection(_):
        start, end = next(positions)
        return SimpleNamespace(Start=start, End=end)
    monkeypatch.setattr(adapter, "_selection", selection)
    monkeypatch.setattr("autotype.hybrid_word.time.sleep", lambda _: None)
    adapter._wait_for_deletion(None, 3, 6)
    assert list(positions) == []
