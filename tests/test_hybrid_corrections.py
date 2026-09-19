from __future__ import annotations

import pytest

from autotype.actions import Pause
from autotype.hybrid_corrections import DelayedCorrection, HybridCorrectionStep, LocalCorrection, TypeSegment, build_hybrid_run_plan
from autotype.hybrid_runner import _ResumeCheckedExecutor
from autotype.hybrid_model import HybridRun
from autotype.hybrid_word import (
    HybridRunLease,
    HybridSyncTrace,
    HybridWordAdapter,
    HybridWordContext,
    HybridWordError,
    _reconciliation_comparison,
    _word_text_matches,
)


def _render_plan(plan) -> str:
    rendered = ""
    for event in plan.events:
        if isinstance(event, TypeSegment):
            rendered += event.text
        elif isinstance(event, LocalCorrection):
            rendered += event.correct_text
        elif isinstance(event, DelayedCorrection):
            start, end = event.target_start, event.target_end
            rendered = rendered[:start] + event.correct_text + rendered[end:]
        elif isinstance(event, Pause):
            continue
    return rendered


def test_delayed_hybrid_plan_is_seeded_and_preserves_final_text() -> None:
    text = "alpha beta gamma delta epsilon zeta eta theta iota kappa"
    first = build_hybrid_run_plan(text, run_id="paragraph 1", profile="careful", typo_rate=0.10, seed=22)
    second = build_hybrid_run_plan(text, run_id="paragraph 1", profile="careful", typo_rate=0.10, seed=22)

    assert first == second
    assert _render_plan(first) == text
    corrections = [event for event in first.events if isinstance(event, DelayedCorrection)]
    assert corrections
    assert all(event.run_id == "paragraph 1" and event.delay_words >= 1 for event in corrections)


def test_delayed_hybrid_plan_uses_no_navigation_actions() -> None:
    plan = build_hybrid_run_plan(
        "one two three four five six seven eight nine ten",
        run_id="paragraph 1",
        profile="careful",
        typo_rate=0.10,
        seed=22,
    )
    assert all(isinstance(event, (TypeSegment, LocalCorrection, DelayedCorrection, Pause)) for event in plan.events)


def test_run_lease_replaces_variable_length_target_and_restores_return_caret() -> None:
    lease = HybridRunLease(document=object(), target="paragraph 1", run_start=10, logical_caret=10)
    lease.record_text("heello world")
    lease.delete_span(0, 6, "heello")
    assert lease.rendered_text == " world"
    assert lease.logical_caret == 10
    lease.record_text("hello")
    lease.restore_caret(len(lease.rendered_text))
    assert lease.rendered_text == "hello world"
    assert lease.logical_caret == 21


def test_run_lease_refuses_cross_run_delayed_deletion() -> None:
    lease = HybridRunLease(document=object(), target="paragraph 1", run_start=10, logical_caret=13, rendered_text="abc")
    try:
        lease.delete_span(0, 4, "abcd")
    except HybridWordError as exc:
        assert "owned run" in str(exc)
    else:  # pragma: no cover
        raise AssertionError("cross-run deletion was accepted")


def test_word_projection_accepts_only_line_breaks_and_one_typographic_dash() -> None:
    assert _word_text_matches("line\rnext", "line\nnext")
    assert _word_text_matches("--target", "--target")
    assert _word_text_matches("\u2013target", "--target")
    assert _word_text_matches("\u2014target", "--target")
    assert not _word_text_matches("-target", "--target")
    assert not _word_text_matches("\u201ctext\u201d", '"text"')
    assert not _word_text_matches("target", "targets")


def test_run_lease_maps_variable_word_boundaries_after_middle_replacement() -> None:
    lease = HybridRunLease(
        document=object(), target="paragraph 1", run_start=100, logical_caret=106,
        rendered_text="abcdef", word_boundaries=[100, 101, 102, 103, 104, 105, 106],
    )
    lease.delete_span(2, 4, "cd")
    assert lease.rendered_text == "abef"
    assert lease.logical_offset == 2
    assert lease.word_boundaries == [100, 101, 102, 103, 104]
    lease.record_text("XYZ")
    assert lease.rendered_text == "abXYZef"
    assert lease.logical_offset == 5
    assert lease.logical_caret == 105


def test_observed_word_caret_can_reconcile_explicit_dash_projection() -> None:
    document = _Document("\u2013")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(1, 1)
    lease = HybridRunLease(
        document, "paragraph 1", 0, 1, rendered_text="--", logical_offset=2, word_boundaries=[0, 1, 1]
    )
    app.Selection.SetRange(1, 1)
    adapter = HybridWordAdapter()
    adapter._reconcile_owned_text(context, lease)
    assert lease.rendered_text == "--"
    assert lease.logical_offset == 2
    assert lease.word_boundaries == [0, None, 1]
    assert lease.observed_word_text == "\u2013"


def test_stale_dash_map_rebuilds_before_following_character() -> None:
    document = _Document("\u2013")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(1, 1)
    lease = HybridRunLease(
        document, "paragraph 1", 0, 2, rendered_text="--", logical_offset=2, word_boundaries=[0, 1, 2]
    )
    adapter = HybridWordAdapter()

    adapter._reconcile_owned_text(context, lease)
    assert lease.word_boundaries == [0, None, 1]
    with pytest.raises(HybridWordError, match="inside a compressed"):
        lease.word_position(1)

    document.text = "\u2013t"
    app.Selection.SetRange(2, 2)
    adapter.observe_typed_text(context, lease, "t")
    assert lease.rendered_text == "--t"
    assert lease.logical_offset == 3
    assert lease.logical_caret == 2
    assert lease.word_boundaries == [0, None, 1, 2]


def test_genuine_backward_caret_after_projection_still_fails_closed() -> None:
    lease = HybridRunLease(
        object(), "paragraph 1", 0, 2, rendered_text="--", logical_offset=2, word_boundaries=[0, None, 1]
    )
    with pytest.raises(HybridWordError, match="moved backwards"):
        lease.record_text("t", observed_caret=0)


@pytest.mark.parametrize(("wrong", "correct"), (("teh", "the"), ("heello", "hello")))
def test_delayed_replacement_after_projected_dash_restores_physical_caret(wrong: str, correct: str) -> None:
    logical = f"--{wrong} later"
    physical = f"\u2014{wrong} later"
    document = _Document(physical)
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(len(physical), len(physical))
    lease = HybridRunLease(
        document,
        "paragraph 1",
        0,
        len(logical),
        rendered_text=logical,
        logical_offset=len(logical),
        word_boundaries=list(range(len(logical) + 1)),
    )
    adapter = HybridWordAdapter()
    adapter._reconcile_owned_text(context, lease)
    correction = DelayedCorrection("paragraph 1", 2, 2 + len(wrong), wrong, correct, len(logical), 1)
    adapter.select_delayed_correction(context, lease, correction)
    executor = _DeletingExecutor(document, app.Selection)
    adapter.delete_delayed_correction(context, lease, correction, executor)
    assert document.text == "\u2014 later"
    for index, character in enumerate(correct, start=1):
        document.text = f"\u2014{correct[:index]} later"
        app.Selection.SetRange(1 + index, 1 + index)
        adapter.observe_typed_text(context, lease, character)
    adapter.restore_delayed_correction(context, lease, correction)
    assert document.text == f"\u2014{correct} later"
    assert app.Selection.Start == len(document.text)
    assert lease.word_position(len(lease.rendered_text)) == len(document.text)


def test_delayed_correction_cannot_select_half_of_projected_dash() -> None:
    document = _Document("\u2014later")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(6, 6)
    lease = HybridRunLease(
        document, "paragraph 1", 0, 7, rendered_text="--later", logical_offset=7,
        word_boundaries=list(range(8)),
    )
    adapter = HybridWordAdapter()
    adapter._reconcile_owned_text(context, lease)
    correction = DelayedCorrection("paragraph 1", 1, 2, "-", "x", 7, 1)
    with pytest.raises(HybridWordError, match="inside a compressed"):
        adapter.select_delayed_correction(context, lease, correction)


def test_reconcile_rejects_genuine_owned_text_mismatch() -> None:
    document = _Document("changed")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(7, 7)
    lease = HybridRunLease(document, "paragraph 1", 0, 7, rendered_text="expected")
    with pytest.raises(HybridWordError, match="owned run text changed"):
        HybridWordAdapter().validate_owned_lease(context, lease)


def test_pause_revalidation_rejects_external_edit_even_if_projection_is_close() -> None:
    document = _Document("changed")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(7, 7)
    lease = HybridRunLease(document, "paragraph 1", 0, 7, rendered_text="changed")
    lease.observed_word_text = "expected"
    with pytest.raises(HybridWordError, match="owned run text changed"):
        HybridWordAdapter().validate_owned_lease(context, lease)


def test_sync_trace_is_bounded_and_never_overwrites_existing_file(tmp_path) -> None:
    path = tmp_path / "sync.jsonl"
    trace = HybridSyncTrace(path)
    lease = HybridRunLease(object(), "paragraph 1", 10, 10)
    for _ in range(600):
        trace.record("state", lease=lease, actual="safe text", expected="safe text", phase="typing")
    trace.flush(outcome="failed", error="diagnostic failure")
    lines = path.read_text(encoding="utf-8").splitlines()
    assert len(lines) == 513
    assert '"outcome": "failed"' in lines[0]
    original = path.read_text(encoding="utf-8")
    second = HybridSyncTrace(path)
    second.record("different")
    second.flush(outcome="completed")
    assert path.read_text(encoding="utf-8") == original


def test_reconciliation_comparison_accounts_for_dash_projection() -> None:
    comparison = _reconciliation_comparison("literal -- prefixes,", "literal \u2013 prefixes,")

    assert comparison["logical_length"] == len("literal -- prefixes,")
    assert comparison["projected_word_length"] == len("literal \u2013 prefixes,")
    assert comparison["actual_word_length"] == comparison["projected_word_length"]
    assert comparison["projection"] == "dash"
    assert comparison["first_difference"]["projected"]["index"] is None
    assert comparison["expected_projected_word"]["excerpt"] == "literal \u2013 prefixes,"


def test_reconciliation_comparison_reports_bounded_character_difference() -> None:
    comparison = _reconciliation_comparison("literal -- prefixes,", "literal \u2013 prefixe,")

    assert comparison["projected_word_length"] == len("literal \u2013 prefixes,")
    assert comparison["actual_word_length"] == len("literal \u2013 prefixe,")
    difference = comparison["first_difference"]
    assert difference["projected"]["character"] == "s"
    assert difference["projected"]["codepoint"] == "U+0073"
    assert difference["actual"]["character"] == ","
    assert difference["actual"]["codepoint"] == "U+002C"
    assert len(comparison["actual_word"]["excerpt"]) <= 40


def test_reconcile_failure_records_comparison_without_changing_fail_closed_result(tmp_path) -> None:
    document = _Document("literal \u2013 prefixe,")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(len(document.text), len(document.text))
    lease = HybridRunLease(document, "paragraph 1", 0, len("literal -- prefixes,"), rendered_text="literal -- prefixes,")
    trace = HybridSyncTrace(tmp_path / "reconcile.jsonl")
    adapter = HybridWordAdapter(sync_trace=trace)

    with pytest.raises(HybridWordError, match="owned run text changed"):
        adapter._reconcile_owned_text(context, lease)

    event = trace._events[-1]
    comparison = event["reconciliation_comparison"]
    assert comparison["actual_word_length"] == len(document.text)
    assert event["observed_word_caret"] == len(document.text)
    assert event["projection"] == "dash"


def test_delayed_backspace_is_not_recorded_as_trailing_backspace() -> None:
    document = _Document("teh later")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(9, 9)
    lease = HybridRunLease(document, "paragraph 1", 0, 9, "teh later")
    correction = DelayedCorrection("paragraph 1", 0, 3, "teh", "the", 9, 1)
    adapter = HybridWordAdapter()
    adapter.select_delayed_correction(context, lease, correction)
    executor = _DeletingExecutor(document, app.Selection)
    adapter.delete_delayed_correction(context, lease, correction, executor)
    assert lease.rendered_text == " later"
    assert lease.logical_offset == 0
    assert executor.keys == ["BACKSPACE"]


class _Font:
    Bold = Italic = Underline = Superscript = Subscript = StrikeThrough = False


class _Range:
    StoryType = 1

    def __init__(self, document, start: int, end: int) -> None:
        self.document, self.Start, self.End = document, start, end

    @property
    def Text(self) -> str:
        return self.document.text[self.Start : self.End]

    def Select(self) -> None:
        self.document.application.Selection.SetRange(self.Start, self.End)


class _Selection:
    StoryType = 1

    def __init__(self, document) -> None:
        self.Document = document
        self.Start = self.End = 0
        self.Font = _Font()

    @property
    def Text(self) -> str:
        return self.Document.text[self.Start : self.End]

    @property
    def Range(self):
        return _Range(self.Document, self.Start, self.End)

    def SetRange(self, start: int, end: int) -> None:
        self.Start, self.End = start, end


class _Document:
    ReadOnly = False
    ProtectionType = -1

    def __init__(self, text: str) -> None:
        self.text = text
        self.application = None

    def Range(self, start: int, end: int):
        return _Range(self, start, end)


class _Application:
    def __init__(self, document) -> None:
        self.Selection = _Selection(document)
        document.application = self


class _DeletingExecutor:
    def __init__(self, document, selection) -> None:
        self.document, self.selection = document, selection
        self.keys: list[str] = []

    def press_key(self, key: str) -> None:
        self.keys.append(key)
        assert key == "BACKSPACE"
        self.document.text = self.document.text[: self.selection.Start] + self.document.text[self.selection.End :]
        self.selection.End = self.selection.Start


def test_word_adapter_selects_only_verified_delayed_word_and_restores_caret() -> None:
    document = _Document("teh later")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(9, 9)
    lease = HybridRunLease(document, "paragraph 1", 0, 9, "teh later")
    correction = DelayedCorrection("paragraph 1", 0, 3, "teh", "the", 9, 1)
    adapter = HybridWordAdapter()

    adapter.select_delayed_correction(context, lease, correction)
    assert (app.Selection.Start, app.Selection.End, app.Selection.Text) == (0, 3, "teh")
    executor = _DeletingExecutor(document, app.Selection)
    adapter.delete_delayed_correction(context, lease, correction, executor)
    assert document.text == " later"
    lease.record_text("the")
    document.text = "the" + document.text
    app.Selection.SetRange(3, 3)
    adapter.restore_delayed_correction(context, lease, correction)
    assert executor.keys == ["BACKSPACE"]
    assert document.text == "the later"
    assert (app.Selection.Start, app.Selection.End) == (9, 9)


def test_word_adapter_rejects_changed_delayed_target_before_deletion() -> None:
    document = _Document("bad later")
    app = _Application(document)
    context = HybridWordContext(app, document, app.Selection)
    app.Selection.SetRange(9, 9)
    lease = HybridRunLease(document, "paragraph 1", 0, 9, "bad later")
    correction = DelayedCorrection("paragraph 1", 0, 3, "teh", "the", 9, 1)
    with pytest.raises(HybridWordError, match="expected wrong text"):
        HybridWordAdapter().select_delayed_correction(context, lease, correction)


def test_resume_after_correction_selection_revalidates_that_selection() -> None:
    class Adapter:
        def __init__(self) -> None:
            self.calls: list[str] = []

        def select_delayed_correction(self, *args) -> None:
            self.calls.append("select")

        def resume_delayed_selection(self, *args) -> None:
            self.calls.append("resume-selected")

        def resume_run(self, *args) -> None:
            self.calls.append("resume-run")

    class Focus:
        def ensure_word_foreground(self) -> None:
            return None

    adapter = Adapter()
    correction = DelayedCorrection("paragraph 1", 0, 3, "teh", "the", 4, 1)
    executor = _ResumeCheckedExecutor(
        object(), adapter, object(), Focus(), {"required": False, "paused": False},
        HybridRunLease(object(), "paragraph 1", 0, 0), HybridRun("text"),
    )
    executor.execute_hybrid_correction_step(HybridCorrectionStep("select", correction))
    executor._resume_check["required"] = True
    executor._revalidate_if_needed()
    assert adapter.calls == ["select", "resume-selected"]
