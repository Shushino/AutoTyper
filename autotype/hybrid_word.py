"""COM structure adapter for experimental hybrid typing.

This adapter never launches, closes, saves, or rolls back Microsoft Word.
"""

from __future__ import annotations

import math
import time
import os
import hashlib
import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from .hybrid_corrections import DelayedCorrection
from .hybrid_model import HybridCell, HybridInlineImage, HybridParagraph, HybridRun, HybridTable, PageField
from .word import WordPreflightError, _load_active_object, _selection_is_in_table


class HybridWordError(RuntimeError):
    pass


class HybridSyncTrace:
    """Bounded, opt-in diagnostics for live Hybrid ownership failures."""

    _MAX_EVENTS = 512
    _MAX_EXCERPT = 160

    def __init__(self, path: Path) -> None:
        self.path = path.expanduser()
        self._events: list[dict[str, object]] = []
        self._flushed = False

    @staticmethod
    def _text_details(value: str, *, include_excerpt: bool) -> dict[str, object]:
        details: dict[str, object] = {
            "length": len(value),
            "sha256": hashlib.sha256(value.encode("utf-8")).hexdigest(),
        }
        if include_excerpt:
            if len(value) <= HybridSyncTrace._MAX_EXCERPT:
                excerpt = value
            else:
                half = HybridSyncTrace._MAX_EXCERPT // 2
                excerpt = value[:half] + "…" + value[-half:]
            details["excerpt"] = excerpt
        return details

    @staticmethod
    def _tail_text_details(value: str) -> dict[str, object]:
        details = HybridSyncTrace._text_details(value, include_excerpt=False)
        details["excerpt"] = value[-40:]
        return details

    def record(self, event: str, *, lease: "HybridRunLease | None" = None, actual: str | None = None,
               expected: str | None = None, selection: object | None = None, error: str | None = None,
               phase: str | None = None, **fields: object) -> None:
        if len(self._events) >= self._MAX_EVENTS:
            self._events.pop(0)
        item: dict[str, object] = {"event": event}
        if phase is not None:
            item["phase"] = phase
        include_excerpt = event.endswith("failed") or fields.get("projection") in {"dash", "line-break", "dash+line-break"}
        if lease is not None:
            offset = lease.logical_offset
            item["target"] = lease.target
            item["logical_offset"] = offset
            item["logical_length"] = len(lease.rendered_text)
            item["mapped_word_caret"] = lease.logical_caret
            if offset is not None and lease.word_boundaries is not None:
                lo = max(0, offset - 3)
                hi = min(len(lease.word_boundaries), offset + 4)
                item["boundary_window"] = [
                    {"logical": index, "word": lease.word_boundaries[index]}
                    for index in range(lo, hi)
                ]
            item["logical_text"] = self._text_details(lease.rendered_text, include_excerpt=include_excerpt)
        if selection is not None:
            try:
                item["selection"] = {
                    "start": int(selection.Start),
                    "end": int(selection.End),
                    "story": int(selection.StoryType),
                }
            except Exception:
                item["selection"] = "unavailable"
        if actual is not None:
            item["word_text"] = self._text_details(actual, include_excerpt=include_excerpt)
        if expected is not None:
            item["expected_text"] = self._text_details(expected, include_excerpt=include_excerpt)
        if error is not None:
            item["error"] = error
        item.update(fields)
        self._events.append(item)

    def flush(self, *, outcome: str, error: str | None = None) -> None:
        if self._flushed:
            return
        self._flushed = True
        payload = [{"schema": "autotype.hybrid.sync.v1", "outcome": outcome, "error": error}]
        payload.extend(self._events)
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            with self.path.open("x", encoding="utf-8", newline="\n") as stream:
                for item in payload:
                    stream.write(json.dumps(item, ensure_ascii=False, sort_keys=True) + "\n")
        except Exception:
            # Diagnostics must never replace the original Hybrid result.
            return


@dataclass(frozen=True, slots=True)
class HybridWordContext:
    application: object
    document: object
    selection: object
    numbered_list_autoformat_original: bool | None = None
    autocorrect_replace_quotes_original: bool | None = None
    autoformat_internet_original: bool | None = None
    autocorrect_replace_text_original: bool | None = None
    autocorrect_replace_spelling_original: bool | None = None
    autocorrect_correct_sentence_caps_original: bool | None = None
    number_gallery_level: object | None = None
    number_gallery_start_original: int | None = None
    initial_start: int = 0
    layout_spans: list[tuple[int, int, HybridRun]] = field(default_factory=list)


@dataclass(slots=True)
class HybridRunLease:
    """The exact document position and text currently owned by Hybrid."""

    document: object
    target: str
    run_start: int
    logical_caret: int
    rendered_text: str = ""
    cell_start: int | None = None
    logical_offset: int | None = None
    word_boundaries: list[int | None] | None = None
    observed_word_text: str = ""

    def __post_init__(self) -> None:
        if self.word_boundaries is None:
            self.word_boundaries = [self.run_start]
            for char in self.rendered_text:
                self.word_boundaries.append(self.word_boundaries[-1] + _width(char))
        if self.logical_offset is None:
            try:
                self.logical_offset = self.word_boundaries.index(self.logical_caret)
            except ValueError as exc:
                raise HybridWordError("Hybrid caret is not on a Word text boundary.") from exc
        if not 0 <= self.logical_offset <= len(self.rendered_text):
            raise HybridWordError("Hybrid lease logical caret is outside the owned text.")
        if len(self.word_boundaries) != len(self.rendered_text) + 1:
            raise HybridWordError("Hybrid lease Word-boundary map is inconsistent with the owned text.")
        defined = [position for position in self.word_boundaries if position is not None]
        if any(right < left for left, right in zip(defined, defined[1:])):
            raise HybridWordError("Hybrid lease Word-boundary map is not monotonic.")
        self.logical_caret = self.word_position(self.logical_offset)

    def word_position(self, offset: int) -> int:
        if not 0 <= offset <= len(self.rendered_text):
            raise HybridWordError("Hybrid logical offset left the owned run.")
        assert self.word_boundaries is not None
        position = self.word_boundaries[offset]
        if position is None:
            raise HybridWordError("Hybrid logical boundary falls inside a compressed Word dash.")
        return position

    def _record_one(self, character: str, observed_caret: int | None = None) -> None:
        assert self.logical_offset is not None
        assert self.word_boundaries is not None
        offset = self.logical_offset
        before_word_caret = self.word_position(offset)
        if observed_caret is None:
            observed_caret = before_word_caret + _width(character)
        if observed_caret < before_word_caret:
            raise HybridWordError("Hybrid Word caret moved backwards while typing.")
        physical_delta = observed_caret - before_word_caret
        self.rendered_text = self.rendered_text[:offset] + character + self.rendered_text[offset:]
        self.word_boundaries = (
            self.word_boundaries[: offset + 1]
            + [observed_caret]
            + [None if position is None else position + physical_delta for position in self.word_boundaries[offset + 1 :]]
        )
        self.logical_offset += 1
        self.logical_caret = observed_caret

    def record_text(self, text: str, observed_caret: int | None = None) -> None:
        normalized = _normalize_word_text(text)
        if observed_caret is not None and len(normalized) != 1:
            raise HybridWordError("Hybrid observed typing must advance one logical character at a time.")
        for character in normalized:
            self._record_one(character, observed_caret if len(normalized) == 1 else None)

    def record_backspace(self) -> None:
        assert self.logical_offset is not None
        assert self.word_boundaries is not None
        if self.logical_offset <= 0 or not self.rendered_text:
            raise HybridWordError(
                f"Hybrid backspace would leave the owned run at {self.target!r}."
            )
        if self.word_boundaries[-2] is None:
            raise HybridWordError("Hybrid backspace would split a compressed Word dash.")
        self.rendered_text = self.rendered_text[:-1]
        self.word_boundaries.pop()
        self.logical_offset -= 1
        self.logical_caret = self.word_boundaries[self.logical_offset]

    def delete_span(self, start_offset: int, end_offset: int, expected_text: str) -> None:
        assert self.logical_offset is not None
        assert self.word_boundaries is not None
        if not 0 <= start_offset < end_offset <= len(self.rendered_text):
            raise HybridWordError("Hybrid correction range left the owned run.")
        if self.rendered_text[start_offset:end_offset] != expected_text:
            raise HybridWordError("Hybrid correction text no longer matches the owned run.")
        word_start = self.word_position(start_offset)
        word_end = self.word_position(end_offset)
        physical_delta = word_end - word_start
        self.rendered_text = self.rendered_text[:start_offset] + self.rendered_text[end_offset:]
        self.word_boundaries = (
            self.word_boundaries[: start_offset + 1]
            + [None if position is None else position - physical_delta for position in self.word_boundaries[end_offset + 1 :]]
        )
        self.logical_offset = start_offset
        self.logical_caret = self.word_position(start_offset)

    def restore_caret(self, offset: int) -> None:
        assert self.word_boundaries is not None
        if not 0 <= offset <= len(self.rendered_text):
            raise HybridWordError("Hybrid correction return position left the owned run.")
        self.logical_offset = offset
        self.logical_caret = self.word_position(offset)


@dataclass(frozen=True, slots=True)
class _WordProjection:
    raw_text: str
    boundaries: list[int | None]
    projected: bool
    kind: str


class HybridWordAdapter:
    _WD_MAIN_TEXT_STORY = 1
    _WD_NO_PROTECTION = -1
    _WD_COLLAPSE_END = 0
    _WD_NUMBER_GALLERY = 2

    def __init__(self, *, active_object: Callable[[str], object] | None = None,
                 sync_trace: HybridSyncTrace | None = None) -> None:
        self._active_object = active_object
        self._active_list_group_id: int | None = None
        self._sync_trace = sync_trace
        self._restored_session_ids: set[int] = set()

    def _trace(self, event: str, *, lease: HybridRunLease | None = None, actual: str | None = None,
               expected: str | None = None, selection: object | None = None, error: Exception | None = None,
               phase: str | None = None, **fields: object) -> None:
        if self._sync_trace is not None:
            self._sync_trace.record(
                event,
                lease=lease,
                actual=actual,
                expected=expected,
                selection=selection,
                error=None if error is None else str(error),
                phase=phase,
                **fields,
            )

    def _validate_destination(self, document, selection) -> int:
        try:
            if bool(document.ReadOnly):
                raise HybridWordError("The active Word document is read-only.")
            if int(document.ProtectionType) != self._WD_NO_PROTECTION:
                raise HybridWordError("The active Word document is protected.")
            start = int(selection.Start)
            if start != int(selection.End):
                raise HybridWordError("Select a collapsed insertion point; hybrid mode will not replace selected text.")
            if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("The insertion point must be in the main document body.")
            if _selection_is_in_table(selection):
                raise HybridWordError("The initial insertion point must not be inside a Word table.")
            return start
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not validate the active Word destination.") from exc

    def confirm_destination(self, context: HybridWordContext) -> None:
        start = self._validate_destination(context.document, self._selection(context))
        if start != context.initial_start:
            raise HybridWordError("The insertion point moved during the countdown.")

    def preflight(self) -> HybridWordContext:
        if os.name != "nt":
            raise HybridWordError("Hybrid mode requires Windows and Microsoft Word.")
        try:
            active_object = self._active_object or _load_active_object()
        except WordPreflightError as exc:
            raise HybridWordError(str(exc)) from exc
        try:
            application = active_object("Word.Application")
        except Exception as exc:
            raise HybridWordError(
                "Could not attach to the running Microsoft Word instance. AutoTyper will not launch it. "
                "If Word is already open, a Windows privilege-level mismatch is a likely cause; "
                "open both Word and AutoTyper normally (without Administrator elevation)."
            ) from exc
        try:
            document = application.ActiveDocument
            selection = application.Selection
        except Exception as exc:
            raise HybridWordError("Microsoft Word has no active document or selection.") from exc
        if document is None or selection is None:
            raise HybridWordError("Microsoft Word has no active document or selection.")
        initial_start = self._validate_destination(document, selection)
        options = None
        autocorrect = None
        captured: list[tuple[object, str, bool]] = []
        try:
            options = application.Options
            autocorrect = application.AutoCorrect
            # Capture every selected value before changing any of them.  The
            # numbered-list option remains required; the two AutoCorrect
            # switches are optional only when the COM member is absent.
            try:
                original_numbered_lists = bool(options.AutoFormatAsYouTypeApplyNumberedLists)
            except Exception as exc:
                raise HybridWordError(
                    "Could not disable Word's numbered-list AutoFormat-as-you-type option before Hybrid mutation."
                ) from exc
            original_replace_quotes = self._capture_optional_session_option(
                options, "AutoFormatAsYouTypeReplaceQuotes"
            )
            original_internet_formatting = self._capture_optional_session_option(
                options, "AutoFormatAsYouTypeApplyInternetFormatting"
            )
            original_replace_text = self._capture_optional_session_option(
                autocorrect, "ReplaceText"
            )
            original_replace_spelling = self._capture_optional_session_option(
                autocorrect, "ReplaceTextFromSpellingChecker"
            )
            try:
                original_sentence_caps = bool(autocorrect.CorrectSentenceCaps)
            except Exception as exc:
                raise HybridWordError(
                    "Could not read Word's sentence-capitalization AutoCorrect option before Hybrid mutation."
                ) from exc
            try:
                number_gallery_level = (
                    application.ListGalleries(self._WD_NUMBER_GALLERY).ListTemplates(1).ListLevels(1)
                )
                original_gallery_start = int(number_gallery_level.StartAt)
            except Exception as exc:
                raise HybridWordError(
                    "Could not read Word's number gallery start value before Hybrid mutation."
                ) from exc
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError(
                "Could not read Word's Hybrid session options before document mutation."
            ) from exc

        captured.append((options, "AutoFormatAsYouTypeApplyNumberedLists", original_numbered_lists))
        if original_replace_quotes is not None:
            captured.append((options, "AutoFormatAsYouTypeReplaceQuotes", original_replace_quotes))
        if original_internet_formatting is not None:
            captured.append((options, "AutoFormatAsYouTypeApplyInternetFormatting", original_internet_formatting))
        if original_replace_text is not None:
            captured.append((autocorrect, "ReplaceText", original_replace_text))
        if original_replace_spelling is not None:
            captured.append((autocorrect, "ReplaceTextFromSpellingChecker", original_replace_spelling))
        captured.append((autocorrect, "CorrectSentenceCaps", original_sentence_caps))
        try:
            for owner, name, _ in captured:
                setattr(owner, name, False)
                if bool(getattr(owner, name)):
                    raise RuntimeError(f"Word did not disable {name}")
        except Exception as exc:
            rollback_failures: list[str] = []
            for owner, name, original in reversed(captured):
                try:
                    setattr(owner, name, original)
                    if bool(getattr(owner, name)) != original:
                        raise RuntimeError(f"Word did not restore {name}")
                except Exception as rollback_failure:
                    rollback_failures.append(f"{name}: {rollback_failure}")
            failure = HybridWordError(
                "Could not disable Word's Hybrid AutoCorrect/AutoFormat session options before Hybrid mutation."
            )
            if rollback_failures:
                failure.add_note("Hybrid preflight option rollback also failed: " + "; ".join(rollback_failures))
            raise failure from exc
        self._active_list_group_id = None
        return HybridWordContext(
            application,
            document,
            selection,
            original_numbered_lists,
            original_replace_quotes,
            original_internet_formatting,
            original_replace_text,
            original_replace_spelling,
            original_sentence_caps,
            number_gallery_level,
            original_gallery_start,
            initial_start=initial_start,
        )

    def restore_session_options(self, context: HybridWordContext) -> None:
        """Restore every captured Word option changed for the complete session."""
        context_id = id(context)
        if context_id in self._restored_session_ids:
            return
        self._restored_session_ids.add(context_id)
        options = context.application.Options
        autocorrect = context.application.AutoCorrect
        values = (
            (options, "AutoFormatAsYouTypeApplyNumberedLists", context.numbered_list_autoformat_original),
            (options, "AutoFormatAsYouTypeReplaceQuotes", context.autocorrect_replace_quotes_original),
            (options, "AutoFormatAsYouTypeApplyInternetFormatting", context.autoformat_internet_original),
            (autocorrect, "ReplaceText", context.autocorrect_replace_text_original),
            (autocorrect, "ReplaceTextFromSpellingChecker", context.autocorrect_replace_spelling_original),
            (autocorrect, "CorrectSentenceCaps", context.autocorrect_correct_sentence_caps_original),
        )
        failures: list[str] = []
        for owner, name, original in values:
            if original is None:
                continue
            try:
                setattr(owner, name, original)
                if bool(getattr(owner, name)) != original:
                    raise RuntimeError(f"Word did not restore {name}")
            except Exception as exc:
                failures.append(f"{name}: {exc}")
        if context.number_gallery_level is not None and context.number_gallery_start_original is not None:
            try:
                context.number_gallery_level.StartAt = context.number_gallery_start_original
                if int(context.number_gallery_level.StartAt) != context.number_gallery_start_original:
                    raise RuntimeError("Word did not restore the number gallery start value")
            except Exception as exc:
                failures.append(f"number gallery StartAt: {exc}")
        if failures:
            raise HybridWordError("Could not restore Word's Hybrid session options: " + "; ".join(failures))

    def _capture_optional_session_option(self, owner: object, name: str) -> bool | None:
        try:
            return bool(getattr(owner, name))
        except AttributeError:
            self._trace("session-option-unavailable", option=name, phase="preflight")
            return None
        except Exception as exc:
            raise HybridWordError(f"Could not read Word AutoCorrect option {name} before Hybrid mutation.") from exc

    def finish_layout(self, context):
        """Keep equal-looking runs distinct without copying source revision history."""
        if not context.layout_spans:
            return
        self.revalidate(context)
        doc = context.document
        styles = {}
        try:
            for start, end, run in context.layout_spans:
                target = doc.Range(start, end)
                # Formatting is optional if Word has transformed or moved the text.
                if target.Text != run.text:
                    continue
                if run.layout_span not in styles:
                    name = f"AutoTyper Span {run.layout_span}"
                    try:
                        doc.Styles.Item(name)
                    except Exception:
                        style = doc.Styles.Add(name, 2)  # wdStyleTypeCharacter
                        style.QuickStyle = False
                        style.UnhideWhenUsed = False
                        styles[run.layout_span] = style
                    else:
                        # Never reuse or redefine a user's style.
                        styles[run.layout_span] = None
                style = styles[run.layout_span]
                if style is not None:
                    target.Style = style
                    self._apply_font(target.Font, run)
        except Exception as exc:
            raise HybridWordError(f"Could not finish character formatting: {exc}") from exc

    def prepare_page_stories(self, context, stories):
        """Use story ranges only. Never move the keyboard into a header or footer."""
        doc = context.document
        try:
            if (doc.Path or doc.Content.End != 1 or doc.Sections.Count != 1
                    or context.initial_start or doc.Shapes.Count):
                raise HybridWordError("Headers and footers require a new blank, unsaved Word document.")
            section = doc.Sections.Item(1)
            for collection in (section.Headers, section.Footers):
                for index in (1, 2, 3):
                    target = collection.Item(index)
                    if target.Exists and (target.Range.Text != "\r" or target.Range.Fields.Count
                                          or target.Shapes.Count or target.Range.InlineShapes.Count):
                        raise HybridWordError("The destination already contains a header or footer.")
            setup = section.PageSetup
            setup.DifferentFirstPageHeaderFooter = stories.first_page
            setup.OddAndEvenPagesHeaderFooter = stories.even_pages
            if stories.header_distance is not None:
                setup.HeaderDistance = stories.header_distance
            if stories.footer_distance is not None:
                setup.FooterDistance = stories.footer_distance
            if stories.start is not None or stories.numbering != "decimal":
                numbers = section.Footers.Item(1).PageNumbers
                numbers.NumberStyle = {"decimal": 0, "upperRoman": 1, "lowerRoman": 2,
                                       "upperLetter": 3, "lowerLetter": 4}[stories.numbering]
                if stories.start is not None:
                    numbers.RestartNumberingAtSection = True
                    numbers.StartingNumber = stories.start
            for story in stories.items:
                collection = section.Headers if story.location == "header" else section.Footers
                target = collection.Item({"default": 1, "first": 2, "even": 3}[story.variant])
                self._write_story(target, story)
            self.confirm_destination(context)
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError(f"Could not prepare headers and footers: {exc}") from exc

    def _write_story(self, target, story):
        if target.Range.Text != "\r" or target.Range.Fields.Count:
            raise HybridWordError("Refusing to replace an existing header or footer.")
        for index, paragraph in enumerate(story.paragraphs):
            if index:
                target.Range.InsertParagraphAfter()
            current = target.Range.Paragraphs.Last.Range
            current.Style = -32 if story.location == "header" else -33  # wdStyleHeader / Footer
            self._apply_paragraph(current, paragraph)
            if paragraph.mark:
                self._apply_font(current.Font, paragraph.mark)
            for item in paragraph.runs:
                point = target.Range.Duplicate
                point.SetRange(point.End - 1, point.End - 1)
                if isinstance(item, PageField):
                    kind = {"PAGE": 33, "NUMPAGES": 26, "SECTIONPAGES": 66}[item.kind]
                    switch = "\\* " + item.number_format if item.number_format else ""
                    field = point.Fields.Add(point, kind, switch, True)
                    self._apply_font(field.Code.Font, item)
                    self._apply_font(field.Result.Font, item)
                else:
                    point.InsertAfter(item.text)
                    self._apply_font(point.Font, item)
        target.Range.Fields.Update()

    def apply_page_layout(self, context, layout) -> bool:
        doc = context.document
        try:
            if (doc.Content.End != 1 or doc.Sections.Count != 1 or doc.Shapes.Count
                    or doc.Path or context.initial_start != 0):
                return False
            setup = doc.PageSetup
            setup.PageWidth = layout.width
            setup.PageHeight = layout.height
            setup.TopMargin = layout.top
            setup.BottomMargin = layout.bottom
            setup.LeftMargin = layout.left
            setup.RightMargin = layout.right
            return True
        except Exception as exc:
            raise HybridWordError(f"Could not apply the source page layout: {exc}") from exc

    def prepare_paragraph(self, context: HybridWordContext, paragraph: HybridParagraph) -> None:
        selection = self._selection(context)
        self._apply_paragraph(selection, paragraph)
        self._apply_list_context(context, selection, paragraph.list_spec)
        # Applying a Word list template can add a tab stop to the first item's indent.
        if paragraph.list_spec and paragraph.left_indent is not None:
            selection.ParagraphFormat.LeftIndent = paragraph.left_indent
            if paragraph.first_line_indent is not None:
                selection.ParagraphFormat.FirstLineIndent = paragraph.first_line_indent
        if paragraph.mark is not None:
            self.prepare_run(context, paragraph.mark)

    def revalidate(self, context: HybridWordContext) -> None:
        """Confirm the same live destination remains available after a pause."""
        selection = self._selection(context)
        try:
            if bool(context.document.ReadOnly) or int(context.document.ProtectionType) != self._WD_NO_PROTECTION:
                raise HybridWordError("The active Word document is no longer editable.")
            if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("The hybrid typing target is no longer in the main document body.")
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not revalidate the Word destination after pause.") from exc

    def prepare_run(self, context: HybridWordContext, run: HybridRun) -> None:
        selection = self._selection(context)
        self._apply_font(selection.Font, run)

    def _apply_font(self, font, run: HybridRun) -> None:
        font.Bold = run.bold
        font.Italic = run.italic
        font.Underline = run.underline
        try:
            if run.font_name is not None:
                font.Name = run.font_name
            if run.kerning is not None:
                font.Kerning = run.kerning
            if run.ligatures is not None:
                font.Ligatures = run.ligatures
            if run.font_size is not None:
                font_size = float(run.font_size)
                if not math.isfinite(font_size) or font_size <= 0:
                    raise HybridWordError(f"Hybrid run has invalid font size {run.font_size!r} pt.")
                font.Size = font_size
            # Hybrid destinations start from Word's default styles, which can
            # introduce theme blue into an otherwise black-and-white source.
            # Apply an explicit black fallback when the source has no direct
            # RGB colour.
            font.Color = self._word_color(run.font_color if run.font_color is not None else 0)
            font.Superscript = run.superscript
            font.Subscript = run.subscript and not run.superscript
            font.StrikeThrough = run.strikethrough
        except HybridWordError:
            raise
        except Exception as exc:
            detail = self._com_error_detail(exc)
            raise HybridWordError(f"Microsoft Word failed while applying hybrid run typography: {detail}") from exc

    def insert_line_break(self, context):
        selection = self._selection(context)
        try:
            if selection.Start != selection.End or selection.StoryType != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("A manual line break requires a collapsed body caret.")
            selection.InsertBreak(6)  # wdLineBreak
        except Exception as exc:
            raise HybridWordError(f"Could not insert a manual line break: {exc}") from exc

    def insert_page_break(self, context: HybridWordContext) -> None:
        selection = self._selection(context)
        try:
            self._validate_destination(context.document, selection)
            selection.InsertBreak(7)  # wdPageBreak
        except Exception as exc:
            raise HybridWordError(f"Could not insert page break: {exc}") from exc

    def reserve_contents(self, context: HybridWordContext) -> int:
        selection = self._selection(context)
        return self._validate_destination(context.document, selection)

    def populate_contents(self, context: HybridWordContext, contents) -> None:
        """Fill blank paragraphs from the end so earlier offsets remain valid."""
        self.revalidate(context)
        try:
            doc = context.document
            created = []
            for position, spec in reversed(contents):
                point = doc.Range(position, position)
                if point.Paragraphs.Item(1).Range.Text != "\r":
                    raise HybridWordError("The reserved contents paragraph changed.")
                toc = doc.TablesOfContents.Add(
                    Range=point, UseHeadingStyles=True, UpperHeadingLevel=spec.first_level,
                    LowerHeadingLevel=spec.last_level, UseHyperlinks=spec.hyperlinks,
                    IncludePageNumbers=True, RightAlignPageNumbers=True,
                )
                self._configure_contents(toc, spec)
                created.append(toc)
            doc.Repaginate()
            for toc in created:
                toc.UpdatePageNumbers()
        except Exception as exc:
            raise HybridWordError(f"Could not create the Word table of contents: {exc}") from exc

    @staticmethod
    def _configure_contents(toc, spec):
        # Word can ignore Add's hyperlink flag. Rebuild only the supported
        # switches, never execute a field instruction taken verbatim from input.
        field = toc.Range.Fields.Item(1)
        if not field.Code.Text.strip().upper().startswith("TOC "):
            raise HybridWordError("Word returned an unexpected contents field.")
        code = f' TOC \\o "{spec.first_level}-{spec.last_level}"'
        if spec.hyperlinks:
            code += r" \h"
        if spec.hide_web_page_numbers:
            code += r" \z"
        if spec.use_outline_levels:
            code += r" \u"
        field.Code.Text = code + " "
        toc.Update()
        if bool(toc.UseHyperlinks) != spec.hyperlinks:
            raise HybridWordError("Word did not apply the requested TOC hyperlink setting.")

    def insert_floating_image(self, context, image_path, image):
        selection = self._selection(context)
        pos = image.placement
        try:
            start = self._validate_destination(context.document, selection)
            old_end = int(context.document.Content.End)
            paragraph_start = int(selection.Range.Paragraphs.Item(1).Range.Start)
            # Shapes.AddPicture can attach to the *preceding* paragraph when
            # the current one is empty. Pin the picture at the caret first.
            shape = context.document.InlineShapes.AddPicture(
                FileName=str(image_path), LinkToFile=False, SaveWithDocument=True,
                Range=selection.Range.Duplicate,
            ).ConvertToShape()
            shape.LockAspectRatio = False
            shape.Width = image.width_emu / 12700
            shape.Height = image.height_emu / 12700
            wrap = shape.WrapFormat
            wrap.Type = {"Square": 0, "Front": 3, "TopAndBottom": 4, "Behind": 5}[pos.wrap]
            if pos.wrap == "Square":
                wrap.Side = {"bothSides": 0, "left": 1, "right": 2, "largest": 3}[pos.side]
            wrap.AllowOverlap = pos.overlap
            for edge, distance in zip(("Top", "Bottom", "Left", "Right"), pos.distances):
                setattr(wrap, "Distance" + edge, distance / 12700)
            shape.RelativeHorizontalPosition = {"margin": 0, "page": 1, "column": 2, "character": 3}[pos.horizontal]
            shape.RelativeVerticalPosition = {"margin": 0, "page": 1, "paragraph": 2, "line": 3}[pos.vertical]
            shape.Left = pos.left / 12700
            shape.Top = pos.top / 12700
            shape.LockAnchor = pos.locked
            # In print layout Word may allocate a hidden story position for
            # the anchor. Only advance for a verified non-text position.
            anchor = int(shape.Anchor.Start)
            if int(shape.Anchor.Paragraphs.Item(1).Range.Start) != paragraph_start:
                raise HybridWordError("Word anchored the picture to a different paragraph.")
            if (anchor <= start and int(context.document.Content.End) == old_end + 1
                    and context.document.Range(anchor, anchor + 1).Text == ""):
                start += 1
            selection.SetRange(start, start)
            if selection.Start != start or selection.End != start:
                raise HybridWordError("Word moved the floating picture caret.")
        except Exception as exc:
            raise HybridWordError(f"Could not place floating picture {image.media_name}: {exc}") from exc

    def insert_inline_image(self, context: HybridWordContext, image_path: Path, image: HybridInlineImage) -> None:
        """Insert one source-order inline picture and restore a collapsed caret after it."""
        selection = self._selection(context)
        try:
            if not image_path.is_file():
                raise HybridWordError(f"Hybrid image materialization is missing: {image_path}")
            if int(selection.Start) != int(selection.End):
                raise HybridWordError("Hybrid requires a collapsed caret before inserting an inline image.")
            if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("Hybrid image insertion must remain in the main document story.")
            width = float(image.width_emu) / 12700.0
            height = float(image.height_emu) / 12700.0
            if not math.isfinite(width) or not math.isfinite(height) or width <= 0 or height <= 0:
                raise HybridWordError("Hybrid inline image has invalid OOXML dimensions.")
            insertion_range = selection.Range.Duplicate
            insertion_range.Collapse(self._WD_COLLAPSE_END)
            shape = context.document.InlineShapes.AddPicture(
                str(image_path), LinkToFile=False, SaveWithDocument=True, Range=insertion_range
            )
            try:
                shape.LockAspectRatio = False
            except Exception:
                pass
            shape.Width = width
            shape.Height = height
            end = int(shape.Range.End)
            selection.SetRange(end, end)
            if int(selection.Start) != end or int(selection.End) != end:
                raise HybridWordError("Word did not restore a collapsed caret after inline image insertion.")
        except HybridWordError:
            raise
        except Exception as exc:
            detail = self._com_error_detail(exc)
            raise HybridWordError(f"Microsoft Word failed while inserting inline image {image.media_name}: {detail}") from exc

    def capture_run_lease(self, context: HybridWordContext, target: str) -> HybridRunLease:
        selection = self._selection(context)
        try:
            if int(selection.Start) != int(selection.End):
                raise HybridWordError("Hybrid requires a collapsed selection before typing a run.")
            if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("The hybrid run target must be in the main document body.")
            cell_start = None
            if _selection_is_in_table(selection):
                cell_start = self._cell_start(selection)
            start = int(selection.Start)
            return HybridRunLease(context.document, target, start, start, cell_start=cell_start)
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not capture the owned hybrid run position.") from exc

    def resume_run(self, context: HybridWordContext, lease: HybridRunLease, run: HybridRun) -> None:
        self._validate_owned_lease(context, lease)
        self.prepare_run(context, run)

    def validate_owned_lease(self, context: HybridWordContext, lease: HybridRunLease) -> None:
        """Validate the current collapsed caret and raw owned text before typing."""
        self._validate_owned_lease(context, lease)

    def _validate_owned_lease(self, context: HybridWordContext, lease: HybridRunLease) -> None:
        selection = self._selection(context)
        try:
            self._validate_context(context, selection)
            if int(selection.Start) != int(selection.End):
                raise HybridWordError("Hybrid resume stopped because Word has a non-collapsed selection.")
            if int(selection.Start) != lease.word_position(lease.logical_offset or 0):
                raise HybridWordError("Hybrid resume stopped because the Word caret moved outside the owned run.")
            self._validate_owned_text(context, selection, lease, strict_snapshot=True)
        except HybridWordError as exc:
            self._trace("owned-lease-failed", lease=lease, selection=selection, error=exc, phase="resume")
            raise
        except Exception as exc:
            failure = HybridWordError("Could not verify the owned hybrid caret after pause.")
            self._trace("owned-lease-failed", lease=lease, selection=selection, error=failure, phase="resume")
            raise failure from exc

    def _validate_context(self, context: HybridWordContext, selection: object) -> None:
        if bool(context.document.ReadOnly) or int(context.document.ProtectionType) != self._WD_NO_PROTECTION:
            raise HybridWordError("The active Word document is no longer editable.")
        if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
            raise HybridWordError("The hybrid typing target is no longer in the main document body.")

    def _validate_owned_text(
        self,
        context: HybridWordContext,
        selection: object,
        lease: HybridRunLease,
        *,
        strict_snapshot: bool,
    ) -> str:
        if lease.cell_start is not None:
            if not _selection_is_in_table(selection) or self._cell_start(selection) != lease.cell_start:
                raise HybridWordError("Hybrid resume stopped because the active table cell changed.")
        end = lease.word_position(len(lease.rendered_text))
        owned_range = context.document.Range(lease.run_start, end)
        story_type = getattr(owned_range, "StoryType", self._WD_MAIN_TEXT_STORY)
        if int(story_type) != self._WD_MAIN_TEXT_STORY:
            raise HybridWordError("The owned hybrid range is outside the main document body.")
        raw_actual = str(owned_range.Text)
        actual = _normalize_word_text(raw_actual)
        if strict_snapshot and lease.observed_word_text and raw_actual != lease.observed_word_text:
            raise HybridWordError("Hybrid resume stopped because the owned run text changed.")
        try:
            projection = _align_word_text(raw_actual, lease.rendered_text, lease.run_start)
        except HybridWordError:
            raise HybridWordError("Hybrid typing stopped because the owned run text changed.")
        lease.observed_word_text = raw_actual
        self._trace(
            "owned-text-validated",
            lease=lease,
            actual=raw_actual,
            expected=lease.rendered_text,
            selection=selection,
            phase="validation",
            projection=projection.kind,
            strict_snapshot=strict_snapshot,
        )
        return actual

    def _reconcile_owned_text(self, context: HybridWordContext, lease: HybridRunLease) -> None:
        selection = self._selection(context)
        raw_actual: str | None = None
        observed_word_caret: int | None = None
        try:
            self._validate_context(context, selection)
            if int(selection.Start) != int(selection.End):
                raise HybridWordError("Hybrid typing stopped because Word has an unexpected selection.")
            observed_word_caret = int(selection.Start)
            if lease.cell_start is not None:
                if not _selection_is_in_table(selection) or self._cell_start(selection) != lease.cell_start:
                    raise HybridWordError("Hybrid typing stopped because the active table cell changed.")
            logical_offset = lease.logical_offset
            if logical_offset is None:
                raise HybridWordError("Hybrid lease has no logical caret.")
            if logical_offset == len(lease.rendered_text):
                end = int(selection.Start)
            else:
                end = lease.word_position(len(lease.rendered_text))
            owned_range = context.document.Range(lease.run_start, end)
            story_type = getattr(owned_range, "StoryType", self._WD_MAIN_TEXT_STORY)
            if int(story_type) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("The owned hybrid range is outside the main document body.")
            raw_actual = str(owned_range.Text)
            projection = _align_word_text(raw_actual, lease.rendered_text, lease.run_start)
            if int(owned_range.End) != projection.boundaries[-1]:
                raise HybridWordError("Hybrid Word range positions could not be aligned safely.")
            lease.word_boundaries = projection.boundaries
            lease.observed_word_text = raw_actual
            mapped_caret = lease.word_position(logical_offset)
            if mapped_caret != int(selection.Start):
                raise HybridWordError("Hybrid typing stopped because Word's caret left the owned boundary.")
            self._trace(
                "owned-text-reconciled",
                lease=lease,
                actual=raw_actual,
                expected=lease.rendered_text,
                selection=selection,
                phase="reconcile",
                projection=projection.kind,
            )
        except HybridWordError as exc:
            fields: dict[str, object] = {}
            if raw_actual is not None:
                comparison = _reconciliation_comparison(lease.rendered_text, raw_actual)
                fields["reconciliation_comparison"] = comparison
                fields["projection"] = comparison["projection"]
            if observed_word_caret is not None:
                fields["observed_word_caret"] = observed_word_caret
            self._trace(
                "owned-text-reconcile-failed",
                lease=lease,
                actual=raw_actual,
                expected=lease.rendered_text,
                selection=selection,
                error=exc,
                phase="reconcile",
                **fields,
            )
            raise
        except Exception as exc:
            fields = {}
            if raw_actual is not None:
                comparison = _reconciliation_comparison(lease.rendered_text, raw_actual)
                fields["reconciliation_comparison"] = comparison
                fields["projection"] = comparison["projection"]
            if observed_word_caret is not None:
                fields["observed_word_caret"] = observed_word_caret
            self._trace(
                "owned-text-reconcile-failed",
                lease=lease,
                actual=raw_actual,
                expected=lease.rendered_text,
                selection=selection,
                error=exc,
                phase="reconcile",
                **fields,
            )
            raise HybridWordError("Could not reconcile the owned hybrid text with Word.") from exc

    def select_delayed_correction(
        self, context: HybridWordContext, lease: HybridRunLease, correction: DelayedCorrection
    ) -> None:
        """Select one verified wrong-word range without keyboard navigation."""
        self._validate_owned_lease(context, lease)
        if correction.run_id != lease.target:
            raise HybridWordError("Hybrid correction does not belong to the active run.")
        try:
            start = lease.word_position(correction.target_start)
            end = lease.word_position(correction.target_end)
            if start < lease.run_start or end > lease.word_position(len(lease.rendered_text)):
                raise HybridWordError("Hybrid correction range leaves the owned run.")
            target = context.document.Range(start, end)
            if int(target.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("Hybrid correction target is outside the main document body.")
            if not _word_text_matches(str(target.Text), correction.expected_wrong_text):
                raise HybridWordError("Hybrid correction stopped because the expected wrong text changed.")
            if lease.cell_start is not None:
                selection = self._selection(context)
                cell_range = selection.Range.Cells.Item(1).Range
                cell_start, cell_end = int(cell_range.Start), int(cell_range.End) - 1
                if not cell_start <= start < end <= cell_end:
                    raise HybridWordError("Hybrid correction range leaves the owned table cell.")
            target.Select()
            selection = self._selection(context)
            if int(selection.Start) != start or int(selection.End) != end:
                raise HybridWordError("Hybrid correction stopped because Word selected an unexpected range.")
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not select the verified hybrid correction target.") from exc

    def delete_delayed_correction(
        self, context: HybridWordContext, lease: HybridRunLease, correction: DelayedCorrection, executor: object
    ) -> None:
        """Delete the currently selected target through one visible Backspace."""
        selection = self._selection(context)
        try:
            start = lease.word_position(correction.target_start)
            end = lease.word_position(correction.target_end)
            if int(selection.Start) != start or int(selection.End) != end:
                raise HybridWordError("Hybrid correction selection changed before deletion.")
            if not _word_text_matches(str(selection.Text), correction.expected_wrong_text):
                raise HybridWordError("Hybrid correction selection text changed before deletion.")
            executor.press_key("BACKSPACE")
            self._wait_for_deletion(context, start, end)
            lease.delete_span(correction.target_start, correction.target_end, correction.expected_wrong_text)
            self._reconcile_owned_text(context, lease)
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not visibly delete the verified hybrid correction target.") from exc

    def resume_delayed_selection(
        self, context: HybridWordContext, lease: HybridRunLease, correction: DelayedCorrection
    ) -> None:
        """Revalidate an intentional correction selection after a pause."""
        try:
            self.revalidate(context)
            self._validate_owned_text(context, self._selection(context), lease, strict_snapshot=True)
            start = lease.word_position(correction.target_start)
            end = lease.word_position(correction.target_end)
            selection = self._selection(context)
            if int(selection.Start) != start or int(selection.End) != end:
                raise HybridWordError("Hybrid correction selection changed while paused.")
            if not _word_text_matches(str(selection.Text), correction.expected_wrong_text):
                raise HybridWordError("Hybrid correction target changed while paused.")
            if lease.cell_start is not None:
                cell_range = selection.Range.Cells.Item(1).Range
                cell_start, cell_end = int(cell_range.Start), int(cell_range.End) - 1
                if not cell_start <= start < end <= cell_end:
                    raise HybridWordError("Hybrid correction selection left the owned table cell.")
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not verify the selected hybrid correction after pause.") from exc

    def restore_delayed_correction(
        self, context: HybridWordContext, lease: HybridRunLease, correction: DelayedCorrection
    ) -> None:
        """Return to the verified continuation point after visible retyping."""
        delta = len(correction.correct_text) - len(correction.expected_wrong_text)
        offset = correction.return_offset + delta
        try:
            if not 0 <= offset <= len(lease.rendered_text):
                raise HybridWordError("Hybrid correction return position leaves the owned run.")
            self._validate_owned_text(context, self._selection(context), lease, strict_snapshot=False)
            selection = self._selection(context)
            word_position = lease.word_position(offset)
            selection.SetRange(word_position, word_position)
            if int(selection.Start) != word_position or int(selection.End) != word_position:
                raise HybridWordError("Hybrid correction stopped because Word could not restore the owned caret.")
            lease.restore_caret(offset)
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError("Could not restore the hybrid correction caret.") from exc

    @property
    def allow_batching(self):
        return self._sync_trace is None

    def batch_guard(self, context: HybridWordContext):
        """Bind both strict and batched typing to this Word window."""
        try:
            from win32gui import GetForegroundWindow
            handle = int(context.application.ActiveWindow.Hwnd)
        except (ImportError, AttributeError, TypeError, ValueError):
            if hasattr(context.application, "_oleobj_"):
                raise HybridWordError("Cannot identify the destination Word window.")
            return None

        def check():
            if not handle or GetForegroundWindow() != handle:
                raise HybridWordError("The destination Word window lost focus.")
        return check

    def observe_batch(self, context, lease, text):
        # Only append-only runs use this path. Never replay input on lag.
        lease.record_text(text)
        deadline = time.monotonic() + 0.25
        while True:
            selection = self._selection(context)
            caret = int(selection.Start)
            if caret >= lease.logical_caret or time.monotonic() >= deadline:
                break
            if int(selection.End) != caret or caret < lease.logical_caret - sum(map(_width, text)):
                break
            time.sleep(0.01)
        self._reconcile_owned_text(context, lease)

    def observe_typed_text(self, context: HybridWordContext, lease: HybridRunLease, text: str) -> None:
        """Record text using Word's observed caret when it is available."""
        selection = self._selection(context)
        # SendInput can return before Word consumes the key. Wait only for
        # an unchanged, collapsed caret. Never send the key a second time.
        caret = int(selection.Start)
        if caret == lease.logical_caret and int(selection.End) == caret:
            deadline = time.monotonic() + 0.25
            while caret == lease.logical_caret and time.monotonic() < deadline:
                time.sleep(0.01)
                selection = self._selection(context)
                caret = int(selection.Start)
                if int(selection.End) != caret:
                    raise HybridWordError("Hybrid typing stopped because Word has an unexpected selection.")
        self._trace(
            "typed-text-observed",
            lease=lease,
            selection=selection,
            phase="typing",
            typed_length=len(text),
            observed_word_caret=caret,
        )
        try:
            lease.record_text(text, observed_caret=caret)
            self._reconcile_owned_text(context, lease)
        except HybridWordError as exc:
            self._trace("typed-text-failed", lease=lease, selection=selection, error=exc, phase="typing")
            raise

    def _wait_for_deletion(self, context, start, end):
        """Word can consume SendInput asynchronously. Never repeat the key."""
        deadline = time.monotonic() + 0.25
        while True:
            selection = self._selection(context)
            if (int(selection.Start), int(selection.End)) != (start, end):
                return
            if time.monotonic() >= deadline:
                raise HybridWordError("Word did not confirm Backspace before the timeout.")
            time.sleep(0.01)

    def check_trailing_backspace(self, context, lease):
        selection = self._selection(context)
        self._validate_context(context, selection)
        if (not lease.rendered_text or lease.logical_offset != len(lease.rendered_text)
                or int(selection.Start) != lease.logical_caret or int(selection.End) != lease.logical_caret):
            raise HybridWordError("Hybrid stopped before Backspace because the caret or selection changed.")
        self._validate_owned_text(context, selection, lease, strict_snapshot=True)

    def observe_trailing_backspace(self, context: HybridWordContext, lease: HybridRunLease) -> None:
        """Record an ordinary trailing Backspace after Word has processed it."""
        self._wait_for_deletion(context, lease.logical_caret, lease.logical_caret)
        lease.record_backspace()
        self._reconcile_owned_text(context, lease)

    @staticmethod
    def _word_color(rgb: int) -> int:
        if not isinstance(rgb, int) or not 0 <= rgb <= 0xFFFFFF:
            raise HybridWordError(f"Hybrid run has invalid RGB font colour {rgb!r}.")
        return ((rgb & 0xFF) << 16) | (rgb & 0x00FF00) | ((rgb >> 16) & 0xFF)

    def advance_paragraph(self, context: HybridWordContext) -> None:
        self._selection(context).TypeParagraph()

    def create_table(self, context: HybridWordContext, table: HybridTable) -> object:
        rows = len(table.rows)
        columns = len(table.rows[0]) if table.rows else 0
        if not rows or not columns:
            raise HybridWordError("Hybrid mode cannot create an empty table.")
        try:
            self._reset_list_context(context)
            for index, width in enumerate(table.column_widths, start=1):
                if width is None:
                    continue
                numeric_width = float(width)
                if not math.isfinite(numeric_width) or not 0 <= numeric_width <= 1584:
                    raise HybridWordError(
                        f"Hybrid table column {index} has invalid width {width!r} pt; Word accepts 0 to 1584 pt."
                    )
            insertion_range = self._table_insertion_range(context)
            created = context.document.Tables.Add(insertion_range, rows, columns)
            if table.fixed_width:
                created.AllowAutoFit = False
            for index, width in enumerate(table.column_widths, start=1):
                if width is not None:
                    created.Columns.Item(index).Width = float(width)
            if table.alignment is not None:
                created.Rows.Alignment = int(table.alignment)
            for index, keep in enumerate(table.keep_rows, start=1):
                if keep:
                    created.Rows.Item(index).AllowBreakAcrossPages = False
            self._apply_table_grid(created)
            return created
        except HybridWordError:
            raise
        except Exception as exc:
            detail = self._com_error_detail(exc)
            raise HybridWordError(f"Microsoft Word failed while creating a hybrid table: {detail}") from exc

    def prepare_cell(self, context: HybridWordContext, table: object, row: int, column: int, cell: HybridCell) -> None:
        if len(cell.paragraphs) != 1:
            raise HybridWordError("Hybrid mode supports one paragraph per table cell only.")
        try:
            destination = table.Cell(row, column)
            if cell.vertical_alignment is not None:
                destination.VerticalAlignment = int(cell.vertical_alignment)
            target = destination.Range.Duplicate
            target.End = target.End - 1  # Exclude Word's end-of-cell marker.
            target.Collapse(self._WD_COLLAPSE_END)
            target.Select()
        except Exception as exc:
            raise HybridWordError(f"Could not target hybrid table cell {row},{column}.") from exc
        self.prepare_paragraph(context, cell.paragraphs[0])

    def move_after_table(self, context: HybridWordContext, table: object) -> None:
        try:
            target = table.Range.Duplicate
            target.Collapse(self._WD_COLLAPSE_END)
            target.Select()
            self._selection(context).TypeParagraph()
            self._active_list_group_id = None
        except Exception as exc:
            raise HybridWordError("Could not create the paragraph after a hybrid table.") from exc

    @staticmethod
    def _selection(context: HybridWordContext):
        selection = context.application.Selection
        if selection is None:
            raise HybridWordError("The active Word document changed during hybrid typing.")
        selected_document = selection.Document
        if selected_document is not context.document:
            if hasattr(context.document, "_oleobj_"):
                if selected_document._oleobj_ != context.document._oleobj_:
                    raise HybridWordError("The active Word document changed during hybrid typing.")
                return selection
            selected_name = getattr(selected_document, "FullName", getattr(selected_document, "Name", None))
            expected_name = getattr(context.document, "FullName", getattr(context.document, "Name", None))
            if selected_name != expected_name:
                raise HybridWordError("The active Word document changed during hybrid typing.")
        return selection

    @staticmethod
    def _cell_start(selection: object) -> int:
        cell_range = selection.Range.Cells.Item(1).Range
        return int(cell_range.Start)

    def _apply_list_context(self, context: HybridWordContext, selection: object, list_spec) -> None:
        list_format = selection.Range.ListFormat
        if list_spec is None:
            self._reset_list_format(list_format)
            return
        if list_spec.group_id == self._active_list_group_id:
            return
        self._reset_list_format(list_format)
        if list_spec.kind == "bullet":
            list_format.ApplyBulletDefault()
        elif list_spec.start_number is not None:
            self._apply_numbered_start(context, list_format, list_spec.start_number)
        else:
            self._start_numbered_list(list_format)
        self._active_list_group_id = list_spec.group_id

    def _apply_numbered_start(self, context: HybridWordContext, list_format: object, start_number: int) -> None:
        """Apply the default numbered template starting exactly at start_number.

        Word's gallery prototype is set immediately before every application and
        ApplyListTemplate snapshots it (verified by the M16.1 live probe), so the
        result never depends on the nearest preceding list. The applied value is
        read back and any mismatch fails closed.
        """
        try:
            level = context.number_gallery_level
            template = context.application.ListGalleries(self._WD_NUMBER_GALLERY).ListTemplates(1)
            level.StartAt = int(start_number)
            list_format.ApplyListTemplate(template, False)
            observed = int(list_format.ListValue)
        except Exception as exc:
            detail = self._com_error_detail(exc)
            raise HybridWordError(
                f"Microsoft Word failed while applying a hybrid numbered list starting at {start_number}: {detail}"
            ) from exc
        self._trace(
            "list-applied",
            phase="list",
            expected_start=start_number,
            observed_value=observed,
        )
        if observed != start_number:
            raise HybridWordError(
                f"Hybrid numbered list applied with value {observed} instead of the expected {start_number}."
            )

    def _start_numbered_list(self, list_format: object) -> None:
        """Apply the default numbered template as a fresh Word list at 1."""
        try:
            list_format.ApplyNumberDefault()
            list_format.ApplyListTemplate(list_format.ListTemplate, False)
        except Exception as exc:
            detail = self._com_error_detail(exc)
            raise HybridWordError(
                f"Microsoft Word failed while restarting a hybrid numbered list at 1: {detail}"
            ) from exc

    def _reset_list_context(self, context: HybridWordContext) -> None:
        if self._active_list_group_id is None:
            return
        self._reset_list_format(self._selection(context).Range.ListFormat)

    def _reset_list_format(self, list_format: object) -> None:
        if self._active_list_group_id is not None:
            list_format.RemoveNumbers()
            self._active_list_group_id = None

    @staticmethod
    def _apply_table_grid(table: object) -> None:
        try:
            table.Borders.Enable = True
        except Exception as exc:
            detail = HybridWordAdapter._com_error_detail(exc)
            raise HybridWordError(f"Microsoft Word failed while applying the hybrid table grid: {detail}") from exc

    def _table_insertion_range(self, context: HybridWordContext):
        """Return a fresh, collapsed range suitable for Tables.Add."""
        selection = self._selection(context)
        try:
            if int(selection.StoryType) != self._WD_MAIN_TEXT_STORY:
                raise HybridWordError("A hybrid table must be inserted in the main document body.")
            if int(selection.Start) != int(selection.End):
                raise HybridWordError("A hybrid table requires a collapsed insertion point.")
            if _selection_is_in_table(selection):
                raise HybridWordError("A hybrid table cannot be inserted inside an existing Word table.")
            insertion_range = selection.Range.Duplicate
            insertion_range.Collapse(self._WD_COLLAPSE_END)
            return insertion_range
        except HybridWordError:
            raise
        except WordPreflightError as exc:
            raise HybridWordError(str(exc)) from exc
        except Exception as exc:
            raise HybridWordError("Could not establish a valid Word range for hybrid table insertion.") from exc

    @staticmethod
    def _com_error_detail(exc: Exception) -> str:
        details: list[str] = []
        message = str(exc).strip()
        if message:
            details.append(message)
        excepinfo = getattr(exc, "excepinfo", None)
        if excepinfo:
            for item in excepinfo:
                if isinstance(item, str) and item.strip() and item not in details:
                    details.append(item.strip())
        hresult = getattr(exc, "hresult", None)
        if hresult is not None:
            value = str(hresult).strip()
            if value and value not in details:
                details.append(f"HRESULT {value}")
        return "; ".join(details) or repr(exc)

    @staticmethod
    def _apply_paragraph(selection: object, paragraph: HybridParagraph) -> None:
        try:
            if paragraph.style_name is not None:
                selection.Style = paragraph.style_name
            fmt = selection.ParagraphFormat
            for attr, value in (("SpaceBefore", paragraph.space_before), ("SpaceAfter", paragraph.space_after),
                                ("KeepWithNext", paragraph.keep_next), ("KeepTogether", paragraph.keep_together),
                                ("RightIndent", paragraph.right_indent)):
                if value is not None:
                    setattr(fmt, attr, value)
            if paragraph.page_break_before is not None:
                fmt.PageBreakBefore = paragraph.page_break_before
            if paragraph.alignment is not None:
                fmt.Alignment = paragraph.alignment
            if paragraph.left_indent is not None:
                fmt.LeftIndent = paragraph.left_indent
            if paragraph.first_line_indent is not None:
                fmt.FirstLineIndent = paragraph.first_line_indent
            if paragraph.line_spacing is not None:
                fmt.LineSpacing = paragraph.line_spacing
            elif paragraph.line_spacing_multiple is not None:
                fmt.LineSpacingRule = 5  # wdLineSpaceMultiple
                fmt.LineSpacing = paragraph.line_spacing_multiple * 12.0
        except Exception as exc:
            raise HybridWordError("Could not establish hybrid paragraph formatting.") from exc


def _normalize_word_text(text: str) -> str:
    """Normalize keyboard line breaks to Word's paragraph-mark representation."""
    return text.replace("\r\n", "\r").replace("\n", "\r")


def _width(char: str) -> int:
    return 2 if ord(char) > 0xFFFF else 1


def _word_units(text: str) -> list[tuple[str, int]]:
    """Return normalized comparison units and their physical character widths."""
    units: list[tuple[str, int]] = []
    index = 0
    while index < len(text):
        if text.startswith("\r\n", index):
            units.append(("\r", 2))
            index += 2
        elif text[index] == "\n":
            units.append(("\r", 1))
            index += 1
        else:
            units.append((text[index], _width(text[index])))
            index += 1
    return units


def _align_word_text(actual: str, expected: str, run_start: int) -> _WordProjection:
    """Align actual Word text to logical text using only the approved projections."""
    actual_units = _word_units(actual)
    expected_units = _word_units(expected)
    boundaries: list[int | None] = [run_start]
    actual_index = expected_index = 0
    physical_position = run_start
    used_dash = used_line_break = False

    while expected_index < len(expected_units):
        if actual_index >= len(actual_units):
            raise HybridWordError("Hybrid typing stopped because the owned run text changed.")
        actual_character, actual_width = actual_units[actual_index]
        expected_character, _ = expected_units[expected_index]
        if actual_character == expected_character:
            physical_position += actual_width
            boundaries.append(physical_position)
            if actual_width != 1:
                used_line_break = True
            actual_index += 1
            expected_index += 1
            continue
        if (
            expected_index + 1 < len(expected_units)
            and expected_units[expected_index][0] == "-"
            and expected_units[expected_index + 1][0] == "-"
            and actual_character in {"\u2013", "\u2014"}
        ):
            used_dash = True
            physical_position += actual_width
            boundaries.append(None)
            boundaries.append(physical_position)
            actual_index += 1
            expected_index += 2
            continue
        raise HybridWordError("Hybrid typing stopped because the owned run text changed.")

    if actual_index != len(actual_units):
        raise HybridWordError("Hybrid typing stopped because the owned run text changed.")
    if len(boundaries) != len(expected) + 1:
        raise HybridWordError("Hybrid projection produced an inconsistent Word-boundary map.")
    if used_dash and used_line_break:
        kind = "dash+line-break"
    elif used_dash:
        kind = "dash"
    elif used_line_break:
        kind = "line-break"
    else:
        kind = "exact"
    return _WordProjection(actual, boundaries, used_dash or used_line_break, kind)


def _reconciliation_comparison(expected_logical: str, actual_word: str) -> dict[str, object]:
    """Build bounded, non-authoritative evidence for a failed text alignment."""
    expected = _normalize_word_text(expected_logical)
    actual = _normalize_word_text(actual_word)
    actual_units = _word_units(actual)
    expected_units = _word_units(expected)
    actual_index = 0
    projected: list[str] = []
    used_dash = used_line_break = False
    expected_index = 0
    while expected_index < len(expected_units):
        expected_character, _ = expected_units[expected_index]
        if actual_index < len(actual_units):
            actual_character, _ = actual_units[actual_index]
            if actual_character == expected_character:
                projected.append(actual_character)
                actual_index += 1
                if expected_character == "\r":
                    used_line_break = True
                expected_index += 1
                continue
            if (
                expected_index + 1 < len(expected_units)
                and expected_units[expected_index][0] == "-"
                and expected_units[expected_index + 1][0] == "-"
                and actual_character in {"\u2013", "\u2014"}
            ):
                projected.append(actual_character)
                used_dash = True
                actual_index += 1
                expected_index += 2
                continue
        projected.append(expected_character)
        expected_index += 1
    projected_text = "".join(projected)
    if used_dash and used_line_break:
        projection = "dash+line-break"
    elif used_dash:
        projection = "dash"
    elif used_line_break:
        projection = "line-break"
    else:
        projection = "exact"

    def character(value: str, index: int | None) -> dict[str, object]:
        if index is None or index < 0 or index >= len(value):
            return {"index": None, "character": None, "codepoint": None}
        item = value[index]
        return {"index": index, "character": item, "codepoint": f"U+{ord(item):04X}"}

    first = min(len(projected_text), len(actual))
    for index in range(first):
        if projected_text[index] != actual[index]:
            first = index
            break
    else:
        first = first if len(projected_text) != len(actual) else None
    if first is None:
        last = None
    else:
        last = min(len(projected_text), len(actual)) - 1
        while last >= first and projected_text[last] == actual[last]:
            last -= 1
        if last < first:
            last = max(len(projected_text), len(actual)) - 1
    return {
        "logical_length": len(expected),
        "projected_word_length": len(projected_text),
        "actual_word_length": len(actual),
        "expected_logical": HybridSyncTrace._tail_text_details(expected),
        "expected_projected_word": HybridSyncTrace._tail_text_details(projected_text),
        "actual_word": HybridSyncTrace._tail_text_details(actual),
        "first_difference": {
            "projected": character(projected_text, first),
            "actual": character(actual, first),
        },
        "last_difference": {
            "projected": character(projected_text, last),
            "actual": character(actual, last),
        },
        "projection": projection,
    }


def _word_text_matches(actual: str, expected: str) -> bool:
    """Compare owned text with only the explicit Word double-hyphen projection."""
    try:
        _align_word_text(actual, _normalize_word_text(expected), 0)
    except HybridWordError:
        return False
    return True
