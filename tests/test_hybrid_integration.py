"""Opt-in live smoke test for experimental hybrid typing.

This test intentionally requires a user-started Word instance and must never
run in ordinary CI or test suites.
"""

from __future__ import annotations

import importlib.util
import os
from pathlib import Path

import pytest

from autotype.config import TypingConfig
from autotype.executors import WindowsExecutor
from autotype.focus import WordFocusGuard
from autotype.hybrid_model import HybridDocumentPlan, HybridParagraph, HybridRun
from autotype.hybrid_runner import HybridRunner
from autotype.hybrid_word import HybridWordAdapter


@pytest.mark.word_integration
def test_hybrid_types_a_simple_paragraph_into_a_disposable_word_document() -> None:
    if os.name != "nt":
        pytest.skip("Hybrid integration requires Windows")
    if importlib.util.find_spec("win32com") is None:
        pytest.skip("pywin32 is not installed")
    if os.environ.get("AUTOTYPER_HYBRID_INTEGRATION") != "1":
        pytest.skip("Set AUTOTYPER_HYBRID_INTEGRATION=1 to opt in")

    from win32com.client import GetActiveObject

    try:
        application = GetActiveObject("Word.Application")
    except Exception:
        pytest.skip("Microsoft Word is not already running")

    target = application.Documents.Add()
    try:
        target.Activate()
        target.Range(0, 0).Select()
        plan = HybridDocumentPlan(Path("integration.docx"), (HybridParagraph((HybridRun("Hybrid smoke test", bold=True),)),))
        result = HybridRunner(
            adapter=HybridWordAdapter(),
            focus_guard=WordFocusGuard(),
            executor=WindowsExecutor(),
            typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
            profile="precise",
            seed=1,
            status=lambda _: None,
        ).run(plan)
        assert result.completed_targets == 1
        assert "Hybrid smoke test" in str(target.Content.Text)
    finally:
        target.Close(SaveChanges=0)


@pytest.mark.word_integration
def test_hybrid_number_gallery_start_at_snapshots_and_restores() -> None:
    """M16.1 probe: gallery StartAt + ApplyListTemplate snapshot semantics.

    Runs in its own invisible Word instance (DispatchEx), never attaches to the
    user's session, and never saves. Proves the start-at-N behaviour the Hybrid
    list adapter relies on:
      P1  StartAt=7 applies and reads back 7 / "7."
      P2  a second application at N=3 does not renumber the first list
      P3  a third interleaved application leaves both earlier lists alone
      P4  restoring the prototype leaves applied lists unchanged
      P5  bullets stay isolated from numbered start-at-N applications
    """
    if os.name != "nt":
        pytest.skip("Hybrid integration requires Windows")
    if importlib.util.find_spec("win32com") is None:
        pytest.skip("pywin32 is not installed")
    if os.environ.get("AUTOTYPER_HYBRID_INTEGRATION") != "1":
        pytest.skip("Set AUTOTYPER_HYBRID_INTEGRATION=1 to opt in")

    import win32com.client

    wd_number_gallery = 2
    application = win32com.client.DispatchEx("Word.Application")
    application.Visible = False
    document = original_start = None
    try:
        document = application.Documents.Add()
        template = application.ListGalleries(wd_number_gallery).ListTemplates(1)
        level = template.ListLevels(1)
        original_start = int(level.StartAt)

        document.Content.Text = "Alpha\rBeta\rGamma\rDelta\rBullet text\r"

        level.StartAt = 7
        document.Paragraphs(1).Range.ListFormat.ApplyListTemplate(template, False)
        first = document.Paragraphs(1).Range
        assert int(first.ListFormat.ListValue) == 7
        assert str(first.ListFormat.ListString).startswith("7")

        level.StartAt = 3
        document.Paragraphs(2).Range.ListFormat.ApplyListTemplate(template, False)
        assert int(document.Paragraphs(1).Range.ListFormat.ListValue) == 7
        assert int(document.Paragraphs(2).Range.ListFormat.ListValue) == 3

        level.StartAt = 5
        document.Paragraphs(3).Range.ListFormat.ApplyListTemplate(template, False)
        assert [int(document.Paragraphs(i).Range.ListFormat.ListValue) for i in (1, 2, 3)] == [7, 3, 5]

        level.StartAt = original_start
        assert [int(document.Paragraphs(i).Range.ListFormat.ListValue) for i in (1, 2, 3)] == [7, 3, 5]

        document.Paragraphs(5).Range.ListFormat.ApplyBulletDefault()
        assert int(document.Paragraphs(5).Range.ListFormat.ListValue) == 1
        assert [int(document.Paragraphs(i).Range.ListFormat.ListValue) for i in (1, 2, 3)] == [7, 3, 5]

    finally:
        try:
            if original_start is not None:
                level.StartAt = original_start
        finally:
            first = level = template = None
            try:
                if document is not None:
                    document.Close(SaveChanges=0)
            finally:
                document = None
                application.Quit(SaveChanges=0)
