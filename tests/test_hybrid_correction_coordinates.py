"""Deterministic M16.2 coordinate tests for Hybrid delayed corrections.

No COM is involved. Rendered plans are replayed against a plain text buffer
through the real ``HybridRunLease`` arithmetic — the same ledger the adapter
drives Word with. The coordinate rule under test: a correction's target moves
only for executed corrections lying entirely before its region, while its
return offset moves with every executed delta.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from autotype.actions import KeyPress, Pause, TypeText
from autotype.cli import _warn_if_trace_path_exists
from autotype.config import TypingConfig
from autotype.focus import WordFocusGuard
from autotype.hybrid_corrections import DelayedCorrection, HybridCorrectionStep, HybridRunPlan, TypeSegment
from autotype.hybrid_runner import HybridRunner
from autotype.hybrid_word import HybridRunLease, HybridSyncTrace, HybridWordError


class _NullAdapter:
    """Plan rendering never touches the adapter."""


class _NullExecutor:
    """Plan rendering never touches the executor."""


def _runner() -> HybridRunner:
    return HybridRunner(
        adapter=_NullAdapter(),
        focus_guard=WordFocusGuard(lambda: True),
        executor=_NullExecutor(),
        typing_config=TypingConfig(words_per_minute=6000),
        profile="natural",
        seed=11,
        hotkey_monitor_factory=lambda **_: None,
        status=lambda _: None,
    )


def _delayed(start: int, end: int, wrong: str, correct: str, return_offset: int) -> DelayedCorrection:
    return DelayedCorrection(
        run_id="paragraph 1, run 1",
        target_start=start,
        target_end=end,
        expected_wrong_text=wrong,
        correct_text=correct,
        return_offset=return_offset,
        delay_words=1,
    )


def _steps(actions: list[object]) -> list[HybridCorrectionStep]:
    return [action for action in actions if isinstance(action, HybridCorrectionStep)]


def _case_a_plan() -> HybridRunPlan:
    """The live M16.2 shape: the later-region correction is due and renders first."""
    return HybridRunPlan(
        run_id="paragraph 1, run 1",
        intended_text="one two three",
        events=(
            TypeSegment("onne"),
            TypeSegment(" "),
            TypeSegment("twoo"),
            TypeSegment(" "),
            TypeSegment("three"),
            Pause(0.2),
            _delayed(5, 9, "twoo", "two", return_offset=15),
            Pause(0.2),
            _delayed(0, 4, "onne", "one", return_offset=15),
        ),
    )


def _case_b_plan() -> HybridRunPlan:
    """Mirror of case A: the earlier-region correction is due and renders first."""
    return HybridRunPlan(
        run_id="paragraph 1, run 1",
        intended_text="one two three",
        events=(
            TypeSegment("onne"),
            TypeSegment(" "),
            TypeSegment("twoo"),
            TypeSegment(" "),
            TypeSegment("three"),
            Pause(0.2),
            _delayed(0, 4, "onne", "one", return_offset=15),
            Pause(0.2),
            _delayed(5, 9, "twoo", "two", return_offset=15),
        ),
    )


def _case_c_plan() -> HybridRunPlan:
    """Three corrections rendered in due order one, three, two... source order one, two, three."""
    return HybridRunPlan(
        run_id="paragraph 1, run 1",
        intended_text="one two three four",
        events=(
            TypeSegment("onne"),
            TypeSegment(" "),
            TypeSegment("twoo"),
            TypeSegment(" "),
            TypeSegment("three"),
            TypeSegment(" "),
            TypeSegment("fouur"),
            Pause(0.2),
            _delayed(5, 9, "twoo", "two", return_offset=21),
            Pause(0.2),
            _delayed(16, 21, "fouur", "four", return_offset=21),
            Pause(0.2),
            _delayed(0, 4, "onne", "one", return_offset=21),
        ),
    )


def _case_d_plan() -> HybridRunPlan:
    """Positive deltas: both wrong words are shorter than their corrections."""
    return HybridRunPlan(
        run_id="paragraph 1, run 1",
        intended_text="two three",
        events=(
            TypeSegment("tw"),
            TypeSegment(" "),
            TypeSegment("thre"),
            Pause(0.2),
            _delayed(0, 2, "tw", "two", return_offset=7),
            Pause(0.2),
            _delayed(3, 7, "thre", "three", return_offset=7),
        ),
    )


def test_render_keeps_earlier_region_unshifted_when_later_region_corrects_first() -> None:
    steps = _steps(_runner()._render_run_plan(_case_a_plan(), None, "paragraph 1", 1))
    assert [(step.correction.target_start, step.correction.target_end) for step in steps] == [
        (5, 9),
        (5, 9),
        (5, 9),
        (5, 9),
        (0, 4),
        (0, 4),
        (0, 4),
        (0, 4),
    ]
    assert [step.correction.return_offset for step in steps] == [15] * 4 + [14] * 4
    assert [step.correction.expected_wrong_text for step in steps] == ["twoo"] * 4 + ["onne"] * 4


def test_render_shifts_later_region_after_earlier_region_corrects_first() -> None:
    steps = _steps(_runner()._render_run_plan(_case_b_plan(), None, "paragraph 1", 1))
    assert [(step.correction.target_start, step.correction.target_end) for step in steps] == [
        (0, 4),
        (0, 4),
        (0, 4),
        (0, 4),
        (4, 8),
        (4, 8),
        (4, 8),
        (4, 8),
    ]
    assert [step.correction.return_offset for step in steps] == [15] * 4 + [14] * 4


def test_render_resolves_three_corrections_in_mixed_due_and_source_order() -> None:
    steps = _steps(_runner()._render_run_plan(_case_c_plan(), None, "paragraph 1", 1))
    assert [(step.correction.target_start, step.correction.target_end) for step in steps] == [
        (5, 9),
        (5, 9),
        (5, 9),
        (5, 9),
        (15, 20),
        (15, 20),
        (15, 20),
        (15, 20),
        (0, 4),
        (0, 4),
        (0, 4),
        (0, 4),
    ]
    assert [step.correction.return_offset for step in steps] == [21] * 4 + [20] * 4 + [19] * 4


def test_render_handles_positive_length_deltas() -> None:
    steps = _steps(_runner()._render_run_plan(_case_d_plan(), None, "paragraph 1", 1))
    assert [(step.correction.target_start, step.correction.target_end) for step in steps] == [
        (0, 2),
        (0, 2),
        (0, 2),
        (0, 2),
        (4, 8),
        (4, 8),
        (4, 8),
        (4, 8),
    ]
    assert [step.correction.return_offset for step in steps] == [7] * 4 + [8] * 4


def test_render_single_correction_matches_planner_coordinates_unchanged() -> None:
    plan = HybridRunPlan(
        run_id="paragraph 1, run 1",
        intended_text="abc word",
        events=(
            TypeSegment("abcc"),
            TypeSegment(" "),
            TypeSegment("word"),
            Pause(0.2),
            _delayed(0, 4, "abcc", "abc", return_offset=9),
        ),
    )
    actions = _runner()._render_run_plan(plan, None, "paragraph 1", 1)
    steps = _steps(actions)
    assert [step.phase for step in steps] == ["select", "delete", "prepare", "restore"]
    correction = steps[0].correction
    assert (correction.target_start, correction.target_end, correction.return_offset) == (0, 4, 9)
    prepare_index = actions.index(steps[2])
    restore_index = actions.index(steps[3])
    assert any(isinstance(action, TypeText) for action in actions[prepare_index + 1 : restore_index])


def test_all_correction_steps_share_one_shifted_correction_object() -> None:
    steps = _steps(_runner()._render_run_plan(_case_a_plan(), None, "paragraph 1", 1))
    assert len(steps) % 4 == 0
    for index in range(0, len(steps), 4):
        group = steps[index : index + 4]
        assert [step.phase for step in group] == ["select", "delete", "prepare", "restore"]
        assert len({id(step.correction) for step in group}) == 1


class _BufferRun:
    """Replays rendered actions the way the adapter drives the real lease."""

    def __init__(self, plan: HybridRunPlan) -> None:
        self.buffer: list[str] = []
        self.caret = 0
        self.selection: tuple[int, int] | None = None
        self.lease = HybridRunLease(document=object(), target=plan.run_id, run_start=0, logical_caret=0)

    def _type(self, text: str) -> None:
        for char in text:
            self.buffer.insert(self.caret, char)
            self.caret += 1
            self.lease.record_text(char, observed_caret=self.caret if len(text) == 1 else None)

    def _backspace_buffer(self) -> None:
        if self.selection is not None:
            start, end = self.selection
            del self.buffer[start:end]
            self.caret = start
            self.selection = None
        else:
            self.caret -= 1
            del self.buffer[self.caret]

    def step(self, action: object) -> None:
        if isinstance(action, TypeText):
            self._type(action.text)
        elif isinstance(action, KeyPress):
            assert action.key == "BACKSPACE"
            self._backspace_buffer()
            self.lease.record_backspace()
        elif isinstance(action, Pause):
            pass
        elif isinstance(action, HybridCorrectionStep):
            correction = action.correction
            if action.phase == "select":
                start = self.lease.word_position(correction.target_start)
                end = self.lease.word_position(correction.target_end)
                assert "".join(self.buffer[start:end]) == correction.expected_wrong_text
                self.selection = (start, end)
            elif action.phase == "delete":
                assert self.selection is not None
                self._backspace_buffer()
                self.lease.delete_span(correction.target_start, correction.target_end, correction.expected_wrong_text)
            elif action.phase == "prepare":
                pass
            elif action.phase == "restore":
                offset = correction.return_offset + len(correction.correct_text) - len(correction.expected_wrong_text)
                self.lease.restore_caret(offset)
                self.caret = self.lease.word_position(offset)
        else:
            raise AssertionError(f"unexpected rendered action: {action!r}")

    def run(self, actions: list[object]) -> None:
        for action in actions:
            self.step(action)


@pytest.mark.parametrize("plan_factory", [_case_a_plan, _case_b_plan, _case_c_plan, _case_d_plan])
def test_replayed_plan_selects_expected_wrong_text_and_restores_source(plan_factory) -> None:
    plan = plan_factory()
    run = _BufferRun(plan)
    run.run(_runner()._render_run_plan(plan, None, "paragraph 1", 1))
    assert "".join(run.buffer) == plan.intended_text
    assert run.lease.rendered_text == plan.intended_text
    assert run.lease.logical_caret == len(plan.intended_text)
    assert run.selection is None


def test_lease_delete_span_fails_closed_when_expected_text_changed() -> None:
    lease = HybridRunLease(document=object(), target="paragraph 1, run 1", run_start=0, logical_caret=0)
    lease.record_text("abcd")
    with pytest.raises(HybridWordError):
        lease.delete_span(1, 3, "xy")


def test_replay_select_fails_closed_when_word_mutates_owned_text() -> None:
    plan = _case_a_plan()
    run = _BufferRun(plan)
    actions = _runner()._render_run_plan(plan, None, "paragraph 1", 1)
    for action in actions:
        if isinstance(action, HybridCorrectionStep) and action.phase == "select":
            assert run.selection is None
            run.buffer[7] = "X"  # Word rewrote a character inside the 'twoo' target.
            with pytest.raises(AssertionError):
                run.step(action)
            return
        run.step(action)
    pytest.fail("plan contained no select step")


def test_trace_path_warning_prints_only_when_path_exists(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    _warn_if_trace_path_exists(tmp_path / "missing-sync.jsonl")
    assert capsys.readouterr().out == ""

    existing = tmp_path / "existing-sync.jsonl"
    existing.write_text("", encoding="utf-8")
    _warn_if_trace_path_exists(existing)
    assert "will NOT be saved" in capsys.readouterr().out


def test_trace_flush_keeps_exclusive_create(tmp_path: Path) -> None:
    path = tmp_path / "trace.jsonl"
    first = HybridSyncTrace(path)
    first.record("typed-text-observed", note="first")
    first.flush(outcome="completed")

    second = HybridSyncTrace(path)
    second.record("typed-text-observed", note="second")
    second.flush(outcome="stopped")

    text = path.read_text(encoding="utf-8")
    assert "first" in text
    assert "second" not in text
    assert '"outcome": "completed"' in text
