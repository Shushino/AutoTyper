from __future__ import annotations

import json
import base64
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.enum.dml import MSO_THEME_COLOR_INDEX
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

import autotype.cli as cli_module
import autotype.hybrid_source as hybrid_source_module
from autotype.actions import KeyPress, TypeText
from autotype.behaviour import apply_human_behaviour
from autotype.config import TypingConfig
from autotype.controller import RunResult, RunState
from autotype.focus import FocusError, WordFocusGuard
from autotype.hybrid_input import load_hybrid_plan
from autotype.hybrid_model import HybridCell, HybridDocumentPlan, HybridInlineImage, HybridListSpec, HybridParagraph, HybridRun, HybridTable, HybridUnsupported
from autotype.hybrid_runner import HybridRunError, HybridRunner, _materialize_images
from autotype.hybrid_word import HybridRunLease, HybridWordAdapter, HybridWordError, HybridSyncTrace


def _docx(tmp_path: Path) -> Path:
    path = tmp_path / "hybrid.docx"
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.alignment = 1
    paragraph.paragraph_format.left_indent = 1440
    paragraph.add_run("Bold").bold = True
    paragraph.add_run(" italic").italic = True
    doc.add_paragraph("Bullet", style="List Bullet")
    doc.add_paragraph("Number", style="List Number")
    table = doc.add_table(rows=2, cols=2)
    for row, values in zip(table.rows, (("A1", "B1"), ("A2", "B2"))):
        for cell, value in zip(row.cells, values):
            cell.text = value
    doc.save(path)
    return path


def _numbering_num_ids(document: Document, num_fmt: str) -> list[int]:
    root = document.part.numbering_part.numbering_definitions._numbering
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    num_ids: list[int] = []
    for num in root.findall("w:num", ns):
        num_id = int(num.get(qn("w:numId")))
        abstract_id = int(num.find("w:abstractNumId", ns).get(qn("w:val")))
        abstract = root.find(f"w:abstractNum[@w:abstractNumId='{abstract_id}']", ns)
        if abstract is None:
            continue
        level = abstract.find("w:lvl", ns)
        if level is None:
            continue
        num_fmt_element = level.find("w:numFmt", ns)
        if num_fmt_element is not None and num_fmt_element.get(qn("w:val")) == num_fmt:
            num_ids.append(num_id)
    return num_ids


def _set_numbering(paragraph, num_id: int, level: int) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), str(level))
    numId = OxmlElement("w:numId")
    numId.set(qn("w:val"), str(num_id))
    numPr.append(ilvl)
    numPr.append(numId)
    pPr.append(numPr)


def test_hybrid_parser_extracts_supported_document_features(tmp_path: Path) -> None:
    plan = load_hybrid_plan(_docx(tmp_path))
    assert plan.paragraph_count == 3
    assert plan.table_count == 1
    assert plan.cell_count == 4
    assert plan.run_count >= 4
    assert plan.list_count == 2
    assert not plan.unsupported


def test_hybrid_parser_preserves_inline_image_order_and_dimensions(tmp_path: Path) -> None:
    image_path = tmp_path / "pixel.png"
    image_path.write_bytes(base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
    ))
    path = tmp_path / "ordered-image.docx"
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("before")
    paragraph.add_run().add_picture(str(image_path), width=Inches(1), height=Inches(2))
    paragraph.add_run("after")
    table = doc.add_table(rows=1, cols=1)
    cell_run = table.cell(0, 0).paragraphs[0].add_run("cell")
    cell_run.add_picture(str(image_path), width=Inches(0.5), height=Inches(0.5))
    doc.save(path)

    plan = load_hybrid_plan(path)
    paragraph_items = plan.blocks[0].runs
    assert [type(item) for item in paragraph_items] == [HybridRun, HybridInlineImage, HybridRun]
    assert paragraph_items[1].width_emu == 914400
    assert paragraph_items[1].height_emu == 1828800
    assert plan.blocks[1].rows[0][0].paragraphs[0].runs[1].width_emu == 457200
    assert plan.image_count == 2
    assert not plan.warnings


def test_hybrid_image_materialization_deduplicates_media_payloads(tmp_path: Path) -> None:
    image = HybridInlineImage("word/media/image1.png", b"same", 12700, 12700)
    repeated = HybridInlineImage("word/media/image1.png", b"same", 25400, 25400)
    plan = HybridDocumentPlan(Path("source.docx"), (HybridParagraph((image, repeated)),))
    paths = _materialize_images(plan, tmp_path)
    assert paths[image] == paths[repeated]
    assert paths[image].read_bytes() == b"same"
    assert len(list(tmp_path.iterdir())) == 1


def test_legacy_doc_source_converts_read_only_and_cleans_up(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = tmp_path / "legacy.doc"
    source.write_bytes(b"legacy")
    converted = _docx(tmp_path)

    class FakeDocument:
        def __init__(self) -> None:
            self.closed = False

        HasVBProject = False

        def SaveAs2(self, target, FileFormat, AddToRecentFiles):
            assert not AddToRecentFiles
            assert FileFormat == 12
            shutil.copyfile(converted, target)

        def Close(self, SaveChanges):
            assert SaveChanges == 0
            self.closed = True

    class FakeDocuments:
        Count = 0

        def __init__(self) -> None:
            self.document = FakeDocument()

        def Open(self, path, **kwargs):
            assert app.AutomationSecurity == 3
            assert kwargs == {"ReadOnly": True, "AddToRecentFiles": False, "Visible": False, "PasswordDocument": ""}
            assert Path(path) != source and Path(path).read_bytes() == source.read_bytes()
            assert app.DisplayAlerts == 0
            return self.document

    class FakeApplication:
        AutomationSecurity = 2
        DisplayAlerts = -1

        def __init__(self) -> None:
            self.Documents = FakeDocuments()

    app = FakeApplication()
    monkeypatch.setattr(hybrid_source_module.os, "name", "nt")
    monkeypatch.setattr(hybrid_source_module, "_load_active_object", lambda: lambda _: app)
    prepared = hybrid_source_module.prepare_hybrid_source(source)
    try:
        assert prepared.converted_legacy_doc
        assert prepared.path.suffix == ".docx"
        assert prepared.path.is_file()
        assert source.read_bytes() == b"legacy"
        assert app.Documents.document.closed
        assert app.AutomationSecurity == 2
    finally:
        prepared.cleanup()
    assert not prepared.path.exists()


def test_legacy_source_never_takes_over_existing_window(tmp_path, monkeypatch):
    from types import SimpleNamespace
    source = tmp_path / "open.doc"
    source.write_bytes(b"legacy")
    current = SimpleNamespace(Path=str(tmp_path), FullName=str(source))
    docs = SimpleNamespace(Count=1, Item=lambda index: current,
                           Open=lambda *a, **kw: pytest.fail("attempted to reopen user document"))
    app = SimpleNamespace(Documents=docs, AutomationSecurity=2, DisplayAlerts=-1)
    monkeypatch.setattr(hybrid_source_module, "_load_active_object", lambda: lambda _: app)
    with pytest.raises(hybrid_source_module.HybridWordError, match="already open"):
        hybrid_source_module.prepare_hybrid_source(source)
    assert app.AutomationSecurity == 2

    docs.Count = 0
    def fail_open(*args, **kwargs):
        assert app.AutomationSecurity == 3
        raise OSError("failed to open")

    docs.Open = fail_open
    with pytest.raises(hybrid_source_module.HybridWordError, match="Could not convert"):
        hybrid_source_module.prepare_hybrid_source(source)
    assert app.AutomationSecurity == 2


def test_hybrid_parser_converts_docx_measurements_to_points(tmp_path: Path) -> None:
    path = tmp_path / "measurements.docx"
    doc = Document()
    exact = doc.add_paragraph()
    exact.paragraph_format.left_indent = Inches(1)
    exact.paragraph_format.first_line_indent = Pt(18)
    exact.paragraph_format.line_spacing = Pt(12)
    relative = doc.add_paragraph()
    relative.paragraph_format.line_spacing = 1.5
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).width = Inches(1)
    table.cell(0, 1).width = Inches(2)
    doc.save(path)

    plan = load_hybrid_plan(path)
    exact_plan = plan.blocks[0]
    relative_plan = plan.blocks[1]
    table_plan = plan.blocks[2]
    assert exact_plan.left_indent == 72.0
    assert exact_plan.first_line_indent == 18.0
    assert exact_plan.line_spacing == 12.0
    assert exact_plan.line_spacing_multiple is None
    assert relative_plan.line_spacing is None
    assert relative_plan.line_spacing_multiple == 1.5
    assert table_plan.column_widths == (72.0, 144.0)


def test_hybrid_parser_extracts_run_typography_and_ignores_theme_colour(tmp_path: Path) -> None:
    path = tmp_path / "run-typography.docx"
    doc = Document()
    paragraph = doc.add_paragraph()
    full = paragraph.add_run("Full")
    full.bold = True
    full.italic = True
    full.underline = True
    full.font.name = "Aptos"
    full.font.size = Pt(13)
    full.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
    plain = paragraph.add_run("Plain")
    theme = paragraph.add_run("Theme")
    theme.font.color.theme_color = MSO_THEME_COLOR_INDEX.ACCENT_1
    doc.save(path)

    runs = load_hybrid_plan(path).blocks[0].runs
    assert runs[0].font_name == "Aptos"
    assert runs[0].font_size == 13.0
    assert runs[0].font_color == 0x123456
    assert runs[0].bold and runs[0].italic and runs[0].underline
    assert runs[1].font_name is None and runs[1].font_size is None and runs[1].font_color is None
    assert runs[2].font_color is None


def test_hybrid_parser_extracts_character_effects_and_normalizes_conflicts(tmp_path: Path) -> None:
    path = tmp_path / "character-effects.docx"
    doc = Document()
    paragraph = doc.add_paragraph()
    superscript = paragraph.add_run("sup")
    superscript.font.superscript = True
    subscript = paragraph.add_run("sub")
    subscript.font.subscript = True
    strike = paragraph.add_run("strike")
    strike.font.strike = True
    paragraph.add_run("normal")
    doc.save(path)

    runs = load_hybrid_plan(path).blocks[0].runs
    assert (runs[0].superscript, runs[0].subscript, runs[0].strikethrough) == (True, False, False)
    assert (runs[1].superscript, runs[1].subscript, runs[1].strikethrough) == (False, True, False)
    assert (runs[2].superscript, runs[2].subscript, runs[2].strikethrough) == (False, False, True)
    assert (runs[3].superscript, runs[3].subscript, runs[3].strikethrough) == (False, False, False)
    assert HybridRun("invalid", superscript=True, subscript=True).subscript is False


def test_hybrid_parser_assigns_logical_list_groups(tmp_path: Path) -> None:
    path = tmp_path / "list-groups.docx"
    doc = Document()
    for text in ("One", "Two", "Three"):
        doc.add_paragraph(text, style="List Number")
    doc.add_paragraph("Normal")
    for text in ("Bullet one", "Bullet two"):
        doc.add_paragraph(text, style="List Bullet")
    doc.add_paragraph("Normal again")
    doc.add_paragraph("Later number", style="List Number")
    doc.save(path)

    plan = load_hybrid_plan(path)
    specs = [block.list_spec for block in plan.blocks]
    assert [(spec.kind, spec.group_id) if spec else None for spec in specs] == [
        ("number", 1), ("number", 1), ("number", 1), None,
        ("bullet", 2), ("bullet", 2), None, ("number", 3),
    ]


def test_hybrid_parser_isolates_list_groups_at_table_boundaries(tmp_path: Path) -> None:
    path = tmp_path / "table-list-boundary.docx"
    doc = Document()
    doc.add_paragraph("Before", style="List Number")
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Cell"
    doc.add_paragraph("After", style="List Number")
    doc.save(path)

    plan = load_hybrid_plan(path)
    before_spec = plan.blocks[0].list_spec
    cell_spec = plan.blocks[1].rows[0][0].paragraphs[0].list_spec
    after_spec = plan.blocks[2].list_spec
    assert before_spec is not None and cell_spec is None and after_spec is not None
    assert before_spec.group_id != after_spec.group_id


def test_hybrid_parser_detects_numpr_lists_with_generic_style(tmp_path: Path) -> None:
    path = tmp_path / "numpr-lists.docx"
    doc = Document()
    decimal_num_id = _numbering_num_ids(doc, "decimal")[0]
    bullet_num_id = _numbering_num_ids(doc, "bullet")[0]
    numbered = doc.add_paragraph("Numbered via numPr", style="List Paragraph")
    _set_numbering(numbered, decimal_num_id, 0)
    bulleted = doc.add_paragraph("Bulleted via numPr", style="List Paragraph")
    _set_numbering(bulleted, bullet_num_id, 0)
    doc.add_paragraph("Plain paragraph")
    doc.save(path)

    plan = load_hybrid_plan(path)
    specs = [block.list_spec for block in plan.blocks]
    assert not plan.unsupported
    assert specs[0] == HybridListSpec("number", 1, 1)
    assert specs[1] == HybridListSpec("bullet", 2)
    assert specs[2] is None


def test_hybrid_parser_continues_numid_groups_across_interruptions(tmp_path: Path) -> None:
    path = tmp_path / "numid-continuity.docx"
    doc = Document()
    title_num_id = _numbering_num_ids(doc, "decimal")[0]
    first = doc.add_paragraph("Title one", style="List Paragraph")
    _set_numbering(first, title_num_id, 0)
    doc.add_paragraph("Intervening plain paragraph")
    second = doc.add_paragraph("Title two", style="List Paragraph")
    _set_numbering(second, title_num_id, 0)
    other = doc.add_paragraph("Other list", style="List Paragraph")
    _set_numbering(other, _numbering_num_ids(doc, "decimal")[1], 0)
    doc.add_paragraph("Break")
    style_list = doc.add_paragraph("Style number", style="List Number")
    doc.save(path)

    plan = load_hybrid_plan(path)
    specs = [block.list_spec for block in plan.blocks]
    assert not plan.unsupported
    assert specs[0] is not None and specs[2] is not None
    assert specs[0].kind == "number" and specs[2].kind == "number"
    assert specs[0].group_id == specs[2].group_id
    assert specs[0].start_number == 1
    assert specs[2].start_number == 2
    assert specs[3].group_id != specs[0].group_id
    assert specs[3].start_number == 1
    # Style-based numbering keeps the legacy restart-at-1 application.
    assert specs[5] == HybridListSpec("number", specs[5].group_id)
    assert specs[5].group_id != specs[3].group_id


def test_hybrid_parser_treats_numid_zero_as_plain_text(tmp_path: Path) -> None:
    path = tmp_path / "numid-zero.docx"
    doc = Document()
    paragraph = doc.add_paragraph("Explicitly unnumbered", style="List Paragraph")
    _set_numbering(paragraph, 0, 0)
    doc.save(path)

    plan = load_hybrid_plan(path)
    assert not plan.unsupported
    assert plan.blocks[0].list_spec is None


def test_hybrid_parser_fails_closed_on_unresolvable_numbering(tmp_path: Path) -> None:
    path = tmp_path / "numpr-unresolvable.docx"
    doc = Document()
    paragraph = doc.add_paragraph("Unknown numId", style="List Paragraph")
    _set_numbering(paragraph, 9999, 0)
    doc.save(path)

    plan = load_hybrid_plan(path)
    assert any(item.kind == "numbering" for item in plan.unsupported)


def test_hybrid_parser_fails_closed_on_nested_numbering(tmp_path: Path) -> None:
    path = tmp_path / "numpr-nested.docx"
    doc = Document()
    decimal_num_id = _numbering_num_ids(doc, "decimal")[0]
    paragraph = doc.add_paragraph("Nested item", style="List Paragraph")
    _set_numbering(paragraph, decimal_num_id, 1)
    doc.save(path)

    plan = load_hybrid_plan(path)
    assert any(item.kind == "nested list" for item in plan.unsupported)


def test_hybrid_parser_reports_merged_and_nested_tables(tmp_path: Path) -> None:
    path = tmp_path / "unsupported.docx"
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(0, 0).add_table(rows=1, cols=1)
    doc.save(path)

    plan = load_hybrid_plan(path)
    assert any(item.kind == "merged table" for item in plan.unsupported)


def test_hybrid_dry_run_does_not_construct_com_adapter(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys) -> None:
    source = _docx(tmp_path)

    class ExplodingAdapter:
        def __init__(self) -> None:
            raise AssertionError("dry-run must not construct the COM adapter")

    monkeypatch.setattr(cli_module, "HybridWordAdapter", ExplodingAdapter)
    assert cli_module.main(["--target", "hybrid", "--dry-run", str(source)]) == 0
    output = capsys.readouterr().out
    assert "HYBRID DRY RUN" in output
    assert "COM: not imported or contacted" in output
    assert "Tables: 1" in output


class _FakeInformation:
    def __call__(self, index: int) -> bool:
        assert index == 12
        return False


class _FakeSelection:
    Start = End = 0
    StoryType = 1
    Information = _FakeInformation()

    def __init__(self, document) -> None:
        self.Document = document
        self.Range = self
        self.Font = _FakeFont()
        self.ParagraphFormat = type("Format", (), {})()
        self.ListFormat = _FakeListFormat()
        self.typed_paragraphs = 0

    def TypeParagraph(self) -> None:
        self.typed_paragraphs += 1


class _FakeListLevel:
    def __init__(self) -> None:
        self._start = 1
        self.history: list[int] = []

    @property
    def StartAt(self) -> int:
        return self._start

    @StartAt.setter
    def StartAt(self, value: int) -> None:
        self._start = int(value)
        self.history.append(self._start)


class _FakeListLevels:
    """One-based COM-style indexing over a single level."""

    def __init__(self) -> None:
        self._levels = {1: _FakeListLevel()}

    def __call__(self, index: int) -> "_FakeListLevel":
        return self._levels[index]


class _FakeGalleryTemplate:
    def __init__(self) -> None:
        self.ListLevels = _FakeListLevels()


class _FakeListGallery:
    def __init__(self) -> None:
        self._templates = {1: _FakeGalleryTemplate()}

    def ListTemplates(self, index: int) -> "_FakeGalleryTemplate":
        return self._templates[index]


class _FakeListGalleries:
    def __init__(self) -> None:
        self._galleries = {2: _FakeListGallery()}  # wdNumberGallery only

    def __call__(self, index: int) -> "_FakeListGallery":
        return self._galleries[index]


class _FakeListFormat:
    def __init__(self) -> None:
        self.operations: list[str] = []
        self.ListTemplate = "default-number-template"
        self._last_gallery_start: int | None = None
        self.forced_value: int | None = None

    def ApplyBulletDefault(self) -> None:
        self.operations.append("bullet")

    def ApplyNumberDefault(self) -> None:
        self.operations.append("number")

    def ApplyListTemplate(self, template, continue_previous) -> None:
        self.operations.append(("restart", template, continue_previous))
        levels = getattr(template, "ListLevels", None)
        if levels is not None:
            self._last_gallery_start = int(levels(1).StartAt)

    def RemoveNumbers(self) -> None:
        self.operations.append("remove")

    @property
    def ListValue(self) -> int | None:
        if self.forced_value is not None:
            return self.forced_value
        return self._last_gallery_start


class _FakeFont:
    def __init__(self) -> None:
        self.Bold = False
        self.Italic = False
        self.Underline = False
        self.Name = "destination-font"
        self.Size = 10.0
        self.Color = 0
        self.Superscript = False
        self.Subscript = False
        self.StrikeThrough = False
        self.fail_property: str | None = None

    def __setattr__(self, name, value) -> None:
        if name != "fail_property" and getattr(self, "fail_property", None) == name:
            raise RuntimeError(f"failed {name}")
        object.__setattr__(self, name, value)


class _FakeDocument:
    ReadOnly = False
    ProtectionType = -1


class _FakeOptions:
    AutoFormatAsYouTypeApplyNumberedLists = True
    AutoFormatAsYouTypeReplaceQuotes = True
    AutoFormatAsYouTypeApplyInternetFormatting = True


class _FakeAutoCorrect:
    ReplaceText = True
    ReplaceTextFromSpellingChecker = True
    CorrectSentenceCaps = True


class _FakeApp:
    def __init__(self) -> None:
        self.ActiveDocument = _FakeDocument()
        self.Selection = _FakeSelection(self.ActiveDocument)
        self.Options = _FakeOptions()
        self.AutoCorrect = _FakeAutoCorrect()
        self.ListGalleries = _FakeListGalleries()


def test_hybrid_adapter_rejects_unsafe_word_context() -> None:
    app = _FakeApp()
    app.ActiveDocument.ReadOnly = True
    with pytest.raises(HybridWordError, match="read-only"):
        HybridWordAdapter(active_object=lambda _: app).preflight()


@pytest.mark.parametrize("original", [False, True])
def test_hybrid_preflight_scopes_numbered_list_autoformat_and_restores_it(original: bool) -> None:
    app = _FakeApp()
    app.Options.AutoFormatAsYouTypeApplyNumberedLists = original
    adapter = HybridWordAdapter(active_object=lambda _: app)

    context = adapter.preflight()
    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is False
    adapter.restore_session_options(context)
    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is original


def test_hybrid_preflight_scopes_autocorrect_replacements_and_restores_them() -> None:
    app = _FakeApp()
    app.AutoCorrect.ReplaceText = True
    app.AutoCorrect.ReplaceTextFromSpellingChecker = False
    adapter = HybridWordAdapter(active_object=lambda _: app)

    context = adapter.preflight()
    assert app.AutoCorrect.ReplaceText is False
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is False
    assert app.AutoCorrect.CorrectSentenceCaps is False
    adapter.restore_session_options(context)
    assert app.AutoCorrect.ReplaceText is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is False
    assert app.AutoCorrect.CorrectSentenceCaps is True


def test_hybrid_preflight_scopes_smart_quote_replacement_and_restores_it() -> None:
    app = _FakeApp()
    app.Options.AutoFormatAsYouTypeReplaceQuotes = True
    adapter = HybridWordAdapter(active_object=lambda _: app)

    context = adapter.preflight()
    assert app.Options.AutoFormatAsYouTypeReplaceQuotes is False
    adapter.restore_session_options(context)
    assert app.Options.AutoFormatAsYouTypeReplaceQuotes is True


def test_hybrid_preflight_scopes_internet_autoforwarding_and_restores_it() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)

    context = adapter.preflight()
    assert app.Options.AutoFormatAsYouTypeApplyInternetFormatting is False
    adapter.restore_session_options(context)
    assert app.Options.AutoFormatAsYouTypeApplyInternetFormatting is True


@pytest.mark.parametrize("original", [False, True])
def test_hybrid_preflight_scopes_sentence_capitalization_and_restores_it(original: bool) -> None:
    app = _FakeApp()
    app.AutoCorrect.CorrectSentenceCaps = original
    adapter = HybridWordAdapter(active_object=lambda _: app)

    context = adapter.preflight()
    assert app.AutoCorrect.CorrectSentenceCaps is False
    assert context.autocorrect_correct_sentence_caps_original is original
    adapter.restore_session_options(context)
    assert app.AutoCorrect.CorrectSentenceCaps is original


def test_hybrid_preflight_fails_closed_when_sentence_caps_cannot_be_read() -> None:
    app = _FakeApp()

    class BrokenAutoCorrect(_FakeAutoCorrect):
        @property
        def CorrectSentenceCaps(self):
            raise RuntimeError("sentence caps read failed")

    app.AutoCorrect = BrokenAutoCorrect()
    with pytest.raises(HybridWordError, match="sentence-capitalization"):
        HybridWordAdapter(active_object=lambda _: app).preflight()
    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is True
    assert app.AutoCorrect.ReplaceText is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is True


def test_hybrid_preflight_rolls_back_sentence_caps_when_disable_fails() -> None:
    app = _FakeApp()

    class FailingSentenceCaps(_FakeAutoCorrect):
        @property
        def CorrectSentenceCaps(self):
            return getattr(self, "_sentence_caps", True)

        @CorrectSentenceCaps.setter
        def CorrectSentenceCaps(self, value):
            if value is False:
                raise RuntimeError("sentence caps disable failed")
            self._sentence_caps = value

    app.AutoCorrect = FailingSentenceCaps()
    with pytest.raises(HybridWordError, match="AutoCorrect/AutoFormat"):
        HybridWordAdapter(active_object=lambda _: app).preflight()
    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is True
    assert app.AutoCorrect.ReplaceText is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is True


def test_hybrid_restore_attempts_sentence_caps_with_other_options() -> None:
    app = _FakeApp()

    class RestoreFailSentenceCaps(_FakeAutoCorrect):
        @property
        def CorrectSentenceCaps(self):
            return getattr(self, "_sentence_caps", True)

        @CorrectSentenceCaps.setter
        def CorrectSentenceCaps(self, value):
            if value is True:
                raise RuntimeError("sentence caps restore failed")
            self._sentence_caps = value

    app.AutoCorrect = RestoreFailSentenceCaps()
    context = HybridWordAdapter(active_object=lambda _: app).preflight()
    with pytest.raises(HybridWordError, match="CorrectSentenceCaps"):
        HybridWordAdapter(active_object=lambda _: app).restore_session_options(context)
    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is True
    assert app.AutoCorrect.ReplaceText is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is True


def test_hybrid_preflight_rolls_back_options_when_a_later_guard_fails() -> None:
    app = _FakeApp()

    class FailingAutoCorrect(_FakeAutoCorrect):
        @property
        def ReplaceTextFromSpellingChecker(self):
            return True

        @ReplaceTextFromSpellingChecker.setter
        def ReplaceTextFromSpellingChecker(self, value):
            if value is False:
                raise RuntimeError("disable failed")

    app.AutoCorrect = FailingAutoCorrect()
    with pytest.raises(HybridWordError, match="Hybrid AutoCorrect/AutoFormat"):
        HybridWordAdapter(active_object=lambda _: app).preflight()

    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is True
    assert app.AutoCorrect.ReplaceText is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is True


def test_hybrid_restore_attempts_all_captured_options_and_reports_failures() -> None:
    app = _FakeApp()

    class RestoreFailAutoCorrect(_FakeAutoCorrect):
        @property
        def ReplaceText(self):
            return getattr(self, "_replace_text", True)

        @ReplaceText.setter
        def ReplaceText(self, value):
            if value is True:
                raise RuntimeError("replace restore failed")
            self._replace_text = value

    app.AutoCorrect = RestoreFailAutoCorrect()
    context = HybridWordAdapter(active_object=lambda _: app).preflight()
    with pytest.raises(HybridWordError, match="ReplaceText"):
        HybridWordAdapter(active_object=lambda _: app).restore_session_options(context)

    assert app.Options.AutoFormatAsYouTypeApplyNumberedLists is True
    assert app.AutoCorrect.ReplaceTextFromSpellingChecker is True


def test_hybrid_preflight_skips_missing_optional_autocorrect_member() -> None:
    app = _FakeApp()

    class PartialAutoCorrect:
        ReplaceText = True
        CorrectSentenceCaps = True

    app.AutoCorrect = PartialAutoCorrect()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    assert app.AutoCorrect.ReplaceText is False
    assert not hasattr(context, "autocorrect_replace_spelling_original") or context.autocorrect_replace_spelling_original is None
    adapter.restore_session_options(context)
    assert app.AutoCorrect.ReplaceText is True


def test_hybrid_preflight_fails_closed_when_numbered_list_option_cannot_be_read() -> None:
    app = _FakeApp()

    class BrokenOptions:
        @property
        def AutoFormatAsYouTypeApplyNumberedLists(self):
            raise RuntimeError("option read failed")

    app.Options = BrokenOptions()
    with pytest.raises(HybridWordError, match="disable Word's numbered-list"):
        HybridWordAdapter(active_object=lambda _: app).preflight()


@pytest.mark.parametrize(
    ("document", "story_type", "message"),
    [
        (None, 1, "no active document"),
        (_FakeDocument(), 6, "main document body"),
        (type("ProtectedDocument", (), {"ReadOnly": False, "ProtectionType": 0})(), 1, "protected"),
    ],
)
def test_hybrid_adapter_preflight_rejects_missing_protected_or_non_main_context(document, story_type, message) -> None:
    app = _FakeApp()
    app.ActiveDocument = document
    app.Selection.Document = document
    app.Selection.StoryType = story_type
    with pytest.raises(HybridWordError, match=message):
        HybridWordAdapter(active_object=lambda _: app).preflight()


def test_hybrid_adapter_explains_attach_failure() -> None:
    with pytest.raises(HybridWordError, match="will not launch"):
        HybridWordAdapter(active_object=lambda _: (_ for _ in ()).throw(OSError("missing"))).preflight()


def test_hybrid_adapter_applies_paragraph_and_run_formatting() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    paragraph = HybridParagraph((HybridRun("text", bold=True, italic=True, underline=True, font_name="Aptos", font_size=13.5, font_color=0x123456, superscript=True, strikethrough=True),), style_name="Heading 1", alignment=1, left_indent=10.0, line_spacing=12.0)
    adapter.prepare_paragraph(context, paragraph)
    adapter.prepare_run(context, paragraph.runs[0])
    assert app.Selection.Style == "Heading 1"
    assert app.Selection.ParagraphFormat.Alignment == 1
    assert app.Selection.ParagraphFormat.LeftIndent == 10.0
    assert app.Selection.Font.Bold is True
    assert app.Selection.Font.Italic is True
    assert app.Selection.Font.Underline is True
    assert app.Selection.Font.Name == "Aptos"
    assert app.Selection.Font.Size == 13.5
    assert app.Selection.Font.Color == 0x563412
    assert app.Selection.Font.Superscript is True
    assert app.Selection.Font.Subscript is False
    assert app.Selection.Font.StrikeThrough is True


def test_hybrid_adapter_preserves_unspecified_run_typography() -> None:
    app = _FakeApp()
    app.Selection.Font.Name = "keep-font"
    app.Selection.Font.Size = 17.0
    app.Selection.Font.Color = 0xABCDEF
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    adapter.prepare_run(context, HybridRun("text"))

    assert app.Selection.Font.Name == "keep-font"
    assert app.Selection.Font.Size == 17.0
    assert app.Selection.Font.Color == 0


def test_hybrid_adapter_resets_character_effects_between_runs() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    for run, expected in (
        (HybridRun("normal"), (False, False, False)),
        (HybridRun("super", superscript=True), (True, False, False)),
        (HybridRun("normal",), (False, False, False)),
        (HybridRun("sub", subscript=True), (False, True, False)),
        (HybridRun("super", superscript=True), (True, False, False)),
        (HybridRun("strike", strikethrough=True), (False, False, True)),
        (HybridRun("normal"), (False, False, False)),
    ):
        adapter.prepare_run(context, run)
        assert (app.Selection.Font.Superscript, app.Selection.Font.Subscript, app.Selection.Font.StrikeThrough) == expected


def test_hybrid_adapter_reports_character_effect_com_failure() -> None:
    app = _FakeApp()
    app.Selection.Font.fail_property = "Superscript"
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="applying hybrid run typography"):
        adapter.prepare_run(context, HybridRun("text", superscript=True))


@pytest.mark.parametrize("font_size", [0, -1, float("nan"), float("inf"), float("-inf")])
def test_hybrid_adapter_rejects_invalid_run_font_size(font_size: float) -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="invalid font size"):
        adapter.prepare_run(context, HybridRun("text", font_size=font_size))


def test_hybrid_adapter_reports_run_typography_com_failure() -> None:
    app = _FakeApp()
    app.Selection.Font.fail_property = "Color"
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="applying hybrid run typography"):
        adapter.prepare_run(context, HybridRun("text", font_color=0xFF0000))


def test_hybrid_adapter_isolates_number_and_bullet_list_groups() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    paragraphs = (
        HybridParagraph((HybridRun("1"),), list_spec=HybridListSpec("number", 1)),
        HybridParagraph((HybridRun("2"),), list_spec=HybridListSpec("number", 1)),
        HybridParagraph((HybridRun("3"),), list_spec=HybridListSpec("number", 1)),
        HybridParagraph((HybridRun("normal"),)),
        HybridParagraph((HybridRun("bullet 1"),), list_spec=HybridListSpec("bullet", 2)),
        HybridParagraph((HybridRun("bullet 2"),), list_spec=HybridListSpec("bullet", 2)),
        HybridParagraph((HybridRun("normal again"),)),
        HybridParagraph((HybridRun("later number"),), list_spec=HybridListSpec("number", 3)),
    )
    for paragraph in paragraphs:
        adapter.prepare_paragraph(context, paragraph)

    assert app.Selection.ListFormat.operations == [
        "number",
        ("restart", "default-number-template", False),
        "remove",
        "bullet",
        "remove",
        "number",
        ("restart", "default-number-template", False),
    ]


def test_hybrid_adapter_reports_numbered_list_restart_failure() -> None:
    app = _FakeApp()

    def fail_restart(template, continue_previous) -> None:
        raise RuntimeError("restart failed")

    app.Selection.ListFormat.ApplyListTemplate = fail_restart
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="restarting a hybrid numbered list at 1"):
        adapter.prepare_paragraph(
            context,
            HybridParagraph((HybridRun("numbered"),), list_spec=HybridListSpec("number", 1)),
        )


def test_hybrid_adapter_applies_explicit_start_on_first_and_resumed_groups() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    level = app.ListGalleries(2).ListTemplates(1).ListLevels(1)

    paragraphs = (
        HybridParagraph((HybridRun("1"),), list_spec=HybridListSpec("number", 1, 1)),
        # Consecutive same-group paragraph: Word continues the applied list itself.
        HybridParagraph((HybridRun("2"),), list_spec=HybridListSpec("number", 1, 2)),
        HybridParagraph((HybridRun("plain"),)),
        # Resumed after interruption: the parser's logical value must be applied.
        HybridParagraph((HybridRun("3"),), list_spec=HybridListSpec("number", 1, 3)),
        HybridParagraph((HybridRun("other"),), list_spec=HybridListSpec("number", 2, 1)),
    )
    for paragraph in paragraphs:
        adapter.prepare_paragraph(context, paragraph)

    assert level.history == [1, 3, 1]
    gallery_applies = [
        op for op in app.Selection.ListFormat.operations
        if op[0] == "restart" and not isinstance(op[1], str)
    ]
    assert len(gallery_applies) == 3
    assert all(op[2] is False for op in gallery_applies)


def test_hybrid_adapter_fails_closed_on_list_value_mismatch() -> None:
    app = _FakeApp()
    app.Selection.ListFormat.forced_value = 4
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="value 4 instead of the expected 7"):
        adapter.prepare_paragraph(
            context,
            HybridParagraph((HybridRun("t"),), list_spec=HybridListSpec("number", 1, 7)),
        )


def test_hybrid_adapter_restores_number_gallery_start_at_session_end() -> None:
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    level = app.ListGalleries(2).ListTemplates(1).ListLevels(1)

    adapter.prepare_paragraph(
        context,
        HybridParagraph((HybridRun("t"),), list_spec=HybridListSpec("number", 1, 7)),
    )
    assert level.StartAt == 7

    adapter.restore_session_options(context)
    assert level.StartAt == 1


def test_hybrid_preflight_fails_closed_when_number_gallery_cannot_be_read() -> None:
    app = _FakeApp()
    del app.ListGalleries
    with pytest.raises(HybridWordError, match="number gallery start value"):
        HybridWordAdapter(active_object=lambda _: app).preflight()


def test_hybrid_list_applied_trace_records_numeric_values(tmp_path: Path) -> None:
    app = _FakeApp()
    trace = HybridSyncTrace(tmp_path / "list-trace.jsonl")
    adapter = HybridWordAdapter(active_object=lambda _: app, sync_trace=trace)
    context = adapter.preflight()

    adapter.prepare_paragraph(
        context,
        HybridParagraph((HybridRun("t"),), list_spec=HybridListSpec("number", 1, 7)),
    )
    trace.flush(outcome="completed", error=None)

    events = [json.loads(line) for line in (tmp_path / "list-trace.jsonl").read_text(encoding="utf-8").splitlines()]
    applied = [event for event in events if event.get("event") == "list-applied"]
    assert len(applied) == 1
    assert applied[0]["phase"] == "list"
    assert applied[0]["expected_start"] == 7
    assert applied[0]["observed_value"] == 7


class _TableInsertionRange:
    def __init__(self, start: int = 10, end: int = 10) -> None:
        self.Start = start
        self.End = end
        self.collapse_direction = None
        self.selected = False

    @property
    def Duplicate(self):
        return _TableInsertionRange(self.Start, self.End)

    def Collapse(self, direction: int) -> None:
        self.collapse_direction = direction
        self.End = self.Start

    def Select(self) -> None:
        self.selected = True


class _TableSelection(_FakeSelection):
    def __init__(self, document) -> None:
        super().__init__(document)
        self.Range = _TableInsertionRange()


class _CreatedTable:
    def __init__(self) -> None:
        self.column_widths = {}
        self.Borders = type("Borders", (), {})()

        class Columns:
            def Item(columns_self, index: int):
                owner = self

                class Column:
                    @property
                    def Width(column_self):
                        return owner.column_widths.get(index)

                    @Width.setter
                    def Width(column_self, value: float) -> None:
                        owner.column_widths[index] = value

                return Column()

        self.Columns = Columns()


class _TableCollection:
    def __init__(self, failure: Exception | None = None) -> None:
        self.failure = failure
        self.received_range = None
        self.received_shape = None
        self.created = _CreatedTable()

    def Add(self, insertion_range, rows: int, columns: int):
        self.received_range = insertion_range
        self.received_shape = (rows, columns)
        if self.failure is not None:
            raise self.failure
        return self.created


class _TableDocument(_FakeDocument):
    def __init__(self, failure: Exception | None = None) -> None:
        self.Tables = _TableCollection(failure)


class _TableApp:
    def __init__(self, failure: Exception | None = None) -> None:
        self.ActiveDocument = _TableDocument(failure)
        self.Selection = _TableSelection(self.ActiveDocument)
        self.Options = _FakeOptions()
        self.AutoCorrect = _FakeAutoCorrect()
        self.ListGalleries = _FakeListGalleries()


def _simple_table() -> HybridTable:
    cell = HybridCell((HybridParagraph((HybridRun("cell"),)),))
    return HybridTable(((cell, cell),))


def test_hybrid_adapter_table_creation_uses_collapsed_duplicate_range() -> None:
    app = _TableApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    created = adapter.create_table(context, _simple_table())

    insertion_range = app.ActiveDocument.Tables.received_range
    assert created is app.ActiveDocument.Tables.created
    assert app.ActiveDocument.Tables.received_shape == (1, 2)
    assert insertion_range is not app.Selection.Range
    assert insertion_range.collapse_direction == adapter._WD_COLLAPSE_END
    assert insertion_range.Start == insertion_range.End
    assert app.ActiveDocument.Tables.created.Borders.Enable is True


def test_hybrid_adapter_table_creation_surfaces_com_detail() -> None:
    app = _TableApp(RuntimeError("invalid insertion range"))
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    with pytest.raises(HybridWordError, match="invalid insertion range") as error:
        adapter.create_table(context, _simple_table())
    assert isinstance(error.value.__cause__, RuntimeError)


def test_hybrid_adapter_applies_point_widths_and_rejects_invalid_widths() -> None:
    app = _TableApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    adapter.create_table(context, HybridTable(_simple_table().rows, (72.0, 144.0)))
    assert app.ActiveDocument.Tables.created.column_widths == {1: 72.0, 2: 144.0}

    failing_app = _TableApp()
    failing_adapter = HybridWordAdapter(active_object=lambda _: failing_app)
    failing_context = failing_adapter.preflight()
    with pytest.raises(HybridWordError, match="invalid width"):
        failing_adapter.create_table(failing_context, HybridTable(_simple_table().rows, (72.0, 2000.0)))
    assert failing_app.ActiveDocument.Tables.received_range is None

    class BrokenBorders:
        @property
        def Enable(self):
            return False

        @Enable.setter
        def Enable(self, value):
            raise RuntimeError("border operation failed")

    border_app = _TableApp()
    border_app.ActiveDocument.Tables.created.Borders = BrokenBorders()
    border_adapter = HybridWordAdapter(active_object=lambda _: border_app)
    border_context = border_adapter.preflight()
    with pytest.raises(HybridWordError, match="applying the hybrid table grid: border operation failed"):
        border_adapter.create_table(border_context, _simple_table())


def test_hybrid_adapter_cell_target_excludes_end_marker() -> None:
    app = _TableApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()

    class CellRange(_TableInsertionRange):
        def __init__(self, start: int, end: int) -> None:
            super().__init__(start, end)
            self.pre_collapse_end = None

        @property
        def Duplicate(self):
            return self

        def Collapse(self, direction: int) -> None:
            self.pre_collapse_end = self.End
            super().Collapse(direction)

    cell_range = CellRange(20, 27)
    cell_range.ListFormat = app.Selection.ListFormat
    app.Selection.Range = cell_range

    class Cell:
        Range = cell_range

    class Table:
        @staticmethod
        def Cell(row: int, column: int):
            assert (row, column) == (1, 1)
            return Cell()

    adapter.prepare_cell(context, Table(), 1, 1, _simple_table().rows[0][0])

    assert cell_range.pre_collapse_end == 26
    assert cell_range.collapse_direction == adapter._WD_COLLAPSE_END
    assert cell_range.selected is True


@pytest.mark.parametrize("selected", [True, False])
def test_countdown_rejects_changed_insertion_point(selected):
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    adapter.confirm_destination(context)
    app.Selection.End += 1
    if not selected:
        app.Selection.Start = app.Selection.End
    with pytest.raises(HybridWordError, match="collapsed|moved"):
        adapter.confirm_destination(context)


class _RecordingAdapter:
    def confirm_destination(self, context):
        pass

    def __init__(self, events: list[str]) -> None:
        self.events = events

    def preflight(self):
        self.events.append("preflight")
        return object()

    def prepare_paragraph(self, context, paragraph) -> None:
        self.events.append("paragraph")

    def prepare_run(self, context, run) -> None:
        self.events.append(f"format:{run.text}")

    def advance_paragraph(self, context) -> None:
        self.events.append("advance")

    def create_table(self, context, table):
        self.events.append("table")
        return object()

    def prepare_cell(self, context, table, row, column, cell) -> None:
        self.events.append(f"cell:{row},{column}")

    def move_after_table(self, context, table) -> None:
        self.events.append("after-table")


class _RestoringAdapter(_RecordingAdapter):
    def __init__(self, events: list[str], *, fail_restore: bool = False) -> None:
        super().__init__(events)
        self.fail_restore = fail_restore

    def restore_session_options(self, context) -> None:
        self.events.append("restore-options")
        if self.fail_restore:
            raise RuntimeError("restore failed")


class _RecordingExecutor:
    def __init__(self, events: list[str]) -> None:
        self.events = events

    def type_text(self, text: str) -> None:
        self.events.append(f"type:{text}")

    def press_key(self, key: str) -> None:
        self.events.append(f"key:{key}")


class _NoopMonitor:
    def __init__(self, **kwargs) -> None:
        self.kwargs = kwargs

    def start(self) -> None:
        return None

    def close(self) -> None:
        return None


class _HandoffController:
    def __init__(self, executor, status_callback, events) -> None:
        self._executor = executor
        self._status_callback = status_callback
        self._events = events

    def run(self, actions, countdown_seconds=None):
        if countdown_seconds:
            self._events.append("handoff-countdown")
            self._status_callback(RunState.COUNTDOWN, "Starting in 5 seconds...")
            return RunResult(RunState.IDLE, 0, 0)
        self._events.append("typing-controller")
        typed = 0
        for action in actions:
            if isinstance(action, TypeText):
                for character in action.text:
                    self._executor.type_text(character)
                    typed += 1
        return RunResult(RunState.IDLE, len(tuple(actions)), typed)


def test_hybrid_runner_orders_structure_format_focus_and_typing() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi", bold=True),)),))
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: events.append("focus") is None),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    result = runner.run(plan)
    assert result.completed_targets == 1
    assert events[:5] == ["preflight", "focus", "paragraph", "format:Hi", "focus"]
    assert events[-2:] == ["type:H", "type:i"]


def test_hybrid_runner_restores_session_options_after_success() -> None:
    events: list[str] = []
    runner = HybridRunner(
        adapter=_RestoringAdapter(events), focus_guard=WordFocusGuard(lambda: True),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi"),)),)))
    assert events[-1] == "restore-options"


def test_hybrid_runner_does_not_mask_failure_when_option_restore_fails() -> None:
    events: list[str] = []
    runner = HybridRunner(
        adapter=_RestoringAdapter(events, fail_restore=True), focus_guard=WordFocusGuard(lambda: False),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    with pytest.raises(HybridRunError, match="before editing") as failure:
        runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi"),)),)))
    assert any("restore failed" in note for note in getattr(failure.value, "__notes__", ()))


def test_hybrid_runner_handoff_precedes_first_focus_check_and_typing() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi"),)),))

    def controller_factory(*, executor, config, status_callback):
        return _HandoffController(executor, status_callback, events)

    def status(message: str) -> None:
        if message.startswith("[Hybrid mode] Switch"):
            events.append("handoff-instruction")
        elif message.startswith("[Hybrid mode] Typing"):
            events.append("typing-status")

    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: events.append("focus") is None),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=5),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, controller_factory=controller_factory,
        status=status,
    )
    runner.run(plan)

    assert events[:9] == [
        "preflight", "handoff-instruction", "handoff-countdown", "focus", "paragraph", "format:Hi",
        "focus", "typing-status", "typing-controller",
    ]
    assert events[-2:] == ["type:H", "type:i"]


@pytest.mark.parametrize("in_table", [False, True])
def test_image_first_handoff_and_cleanup(in_table: bool) -> None:
    events = []
    paths = []

    class Pictures(_RecordingAdapter):
        def insert_inline_image(self, context, path, image):
            assert path.read_bytes() == image.image_data
            paths.append(path)
            events.append("picture")

    image = HybridInlineImage("word/media/logo.png", b"logo", 12700, 12700)
    first = HybridParagraph((image,))
    if in_table:
        first = HybridTable(((HybridCell((first,)),),))
    plan = HybridDocumentPlan(Path("source.docx"), (first, HybridParagraph((HybridRun("A"), image, HybridRun("B")))))
    runner = HybridRunner(
        adapter=Pictures(events), focus_guard=WordFocusGuard(lambda: events.append("focus") is None),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(countdown_seconds=5),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor,
        controller_factory=lambda executor, config, status_callback: _HandoffController(executor, status_callback, events),
        status=lambda _: None,
    )
    assert runner.run(plan).completed_targets == 2
    assert events[:3] == ["preflight", "handoff-countdown", "focus"]
    assert events.count("handoff-countdown") == 1
    assert [e for e in events if e == "picture" or e.startswith("type:")] == ["picture", "type:A", "picture", "type:B"]
    assert paths[0] == paths[1] and not paths[0].parent.exists()


def test_hybrid_runner_failed_focus_after_handoff_does_not_type() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi"),)),))

    def controller_factory(*, executor, config, status_callback):
        return _HandoffController(executor, status_callback, events)

    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: False),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=5),
        profile="precise", seed=None, hotkey_monitor_factory=_NoopMonitor, controller_factory=controller_factory,
        status=lambda message: events.append(message),
    )
    with pytest.raises(HybridRunError, match="before editing"):
        runner.run(plan)

    assert "handoff-countdown" in events
    assert "paragraph" not in events
    assert not any(item.startswith("type:") for item in events)


def test_hybrid_runner_keeps_focus_check_for_later_segments() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(
        Path("source.docx"),
        (HybridParagraph((HybridRun("A"), HybridRun("B"))),),
    )

    def controller_factory(*, executor, config, status_callback):
        return _HandoffController(executor, status_callback, events)

    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: events.append("focus") is None),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=5),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, controller_factory=controller_factory,
        status=lambda _: None,
    )
    runner.run(plan)

    assert events.count("handoff-countdown") == 1
    assert events.count("focus") == 3
    assert [item for item in events if item.startswith("type:")] == ["type:A", "type:B"]


def test_trailing_page_break_does_not_add_an_empty_paragraph():
    from autotype.hybrid_model import HybridPageBreak
    events = []
    class Breaks(_RecordingAdapter):
        def insert_page_break(self, context):
            events.append("page")

    runner = HybridRunner(
        adapter=Breaks(events), focus_guard=WordFocusGuard(lambda: True),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(countdown_seconds=0),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    runner.run(HybridDocumentPlan(Path("source.docx"), (
        HybridParagraph((HybridPageBreak(),)), HybridParagraph(()), HybridParagraph(()),
    )))
    assert events == ["preflight", "paragraph", "page", "paragraph", "advance", "paragraph"]


def test_hybrid_runner_preserves_paragraph_table_paragraph_transition() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(
        Path("source.docx"),
        (
            HybridParagraph((HybridRun("before"),)),
            _simple_table(),
            HybridParagraph((HybridRun("after"),)),
        ),
    )
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: True),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
        profile="precise", seed=1, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )

    runner.run(plan)

    before = events.index("format:before")
    advance = events.index("advance")
    table = events.index("table")
    cell = events.index("cell:1,1")
    after_table = events.index("after-table")
    after = events.index("format:after")
    assert before < advance < table < cell < after_table < after


def test_hybrid_runner_stops_before_typing_after_focus_loss() -> None:
    events: list[str] = []
    plan = HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("Hi"),)),))
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: False),
        executor=_RecordingExecutor(events), typing_config=TypingConfig(words_per_minute=1000, countdown_seconds=0),
        profile="precise", seed=None, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    with pytest.raises(HybridRunError, match="before editing"):
        runner.run(plan)
    assert not any(item.startswith("type:") for item in events)


def test_hybrid_runner_rejects_unsupported_before_com_mutation() -> None:
    plan = HybridDocumentPlan(Path("source.docx"), (), (HybridUnsupported("image", "unsupported"),))
    events: list[str] = []
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: True), executor=_RecordingExecutor(events),
        typing_config=TypingConfig(), profile="precise", seed=None, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    with pytest.raises(HybridRunError, match="cannot safely"):
        runner.run(plan)
    assert events == []


def test_hybrid_runner_reports_preflight_failure_without_typing() -> None:
    class FailingAdapter(_RecordingAdapter):
        def preflight(self):
            raise HybridWordError("no active document")

    events: list[str] = []
    runner = HybridRunner(
        adapter=FailingAdapter(events), focus_guard=WordFocusGuard(lambda: True), executor=_RecordingExecutor(events),
        typing_config=TypingConfig(), profile="precise", seed=None, hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    with pytest.raises(HybridRunError, match="no active document"):
        runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("text"),)),)))
    assert not any(item.startswith("type:") for item in events)


def test_hybrid_passes_typo_rate_to_semantic_planner(monkeypatch: pytest.MonkeyPatch) -> None:
    import autotype.hybrid_runner as hybrid_runner_module
    from autotype.hybrid_corrections import HybridRunPlan, TypeSegment

    calls: list[dict] = []

    def fake_plan(text, **kwargs):
        calls.append(kwargs)
        return HybridRunPlan(kwargs["run_id"], text, (TypeSegment(text),))

    monkeypatch.setattr(hybrid_runner_module, "build_hybrid_run_plan", fake_plan)
    events: list[str] = []
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: True), executor=_RecordingExecutor(events),
        typing_config=TypingConfig(words_per_minute=1000), profile="natural", seed=7, typo_rate=0.2,
        hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )
    runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("text"),)),)))

    assert calls[0]["typo_rate"] == 0.2
    assert calls[0]["profile"] == "natural"


def test_hybrid_rejects_unsafe_navigation_actions_before_typing(monkeypatch: pytest.MonkeyPatch) -> None:
    import autotype.hybrid_runner as hybrid_runner_module

    monkeypatch.setattr(
        hybrid_runner_module,
        "render_run_plan",
        lambda *args, **kwargs: [TypeText("x"), KeyPress("CTRL+SHIFT+LEFT")],
    )
    events: list[str] = []
    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: True), executor=_RecordingExecutor(events),
        typing_config=TypingConfig(words_per_minute=1000), profile="natural", seed=None,
        hotkey_monitor_factory=_NoopMonitor, status=lambda _: None,
    )

    with pytest.raises(HybridRunError, match="unsafe cursor-navigation"):
        runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("text"),)),)))
    assert not any(item.startswith("type:") for item in events)


def test_observe_waits_for_delayed_word_caret_without_replaying(monkeypatch):
    app = _FakeApp()
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    start = app.Selection.Start
    lease = HybridRunLease(context.document, "test", start, start)
    checks = []

    def deliver_key(seconds):
        app.Selection.Start = app.Selection.End = start + 1

    monkeypatch.setattr("autotype.hybrid_word.time.sleep", deliver_key)
    monkeypatch.setattr(adapter, "_reconcile_owned_text", lambda ctx, state: checks.append(state.rendered_text))
    adapter.observe_typed_text(context, lease, "x")
    assert checks == ["x"]
    assert lease.logical_caret == start + 1


def test_hybrid_run_lease_tracks_local_text_and_rejects_cross_run_backspace() -> None:
    lease = HybridRunLease(document=object(), target="paragraph 1", run_start=40, logical_caret=40)
    lease.record_text("abc")
    assert lease.rendered_text == "abc"
    assert lease.logical_caret == 43

    lease.record_backspace()
    assert lease.rendered_text == "ab"
    assert lease.logical_caret == 42
    lease.record_backspace()
    lease.record_backspace()
    with pytest.raises(HybridWordError, match="owned run"):
        lease.record_backspace()


def test_bounded_local_actions_fit_one_hybrid_run_lease() -> None:
    intended = "characteristically"
    actions = apply_human_behaviour(
        [TypeText(intended)], profile="careful", typo_rate=0.10, seed=2024,
        correction_policy="bounded_local",
    )
    lease = HybridRunLease(document=object(), target="paragraph 1", run_start=100, logical_caret=100)
    for action in actions:
        if isinstance(action, TypeText):
            lease.record_text(action.text)
        elif isinstance(action, KeyPress):
            assert action.key == "BACKSPACE"
            lease.record_backspace()

    assert lease.rendered_text == intended
    assert lease.logical_caret == 100 + len(intended)


def test_hybrid_runner_closes_monitor_when_start_fails() -> None:
    events: list[str] = []

    class FailingMonitor:
        def __init__(self, **kwargs) -> None:
            events.append("monitor-created")

        def start(self) -> None:
            events.append("monitor-start")
            raise OSError("hook install failed")

        def close(self) -> None:
            events.append("monitor-close")

    runner = HybridRunner(
        adapter=_RecordingAdapter(events), focus_guard=WordFocusGuard(lambda: True), executor=_RecordingExecutor(events),
        typing_config=TypingConfig(words_per_minute=1000), profile="precise", seed=None,
        hotkey_monitor_factory=FailingMonitor, status=lambda _: None,
    )
    with pytest.raises(HybridRunError, match="hook install failed"):
        runner.run(HybridDocumentPlan(Path("source.docx"), (HybridParagraph((HybridRun("text"),)),)))
    assert events[-3:] == ["monitor-created", "monitor-start", "monitor-close"]


def test_hybrid_resume_requires_the_owned_collapsed_caret_and_text() -> None:
    class RangedDocument(_FakeDocument):
        def Range(self, start: int, end: int):
            return type("Range", (), {"Text": "abc"[start - 10 : end - 10]})()

    app = _FakeApp()
    app.ActiveDocument = RangedDocument()
    app.Selection.Document = app.ActiveDocument
    app.Selection.Start = app.Selection.End = 10
    adapter = HybridWordAdapter(active_object=lambda _: app)
    context = adapter.preflight()
    run = HybridRun("abc", bold=True)
    lease = adapter.capture_run_lease(context, "paragraph 1")
    lease.record_text("abc")

    app.Selection.Start = app.Selection.End = 13
    adapter.resume_run(context, lease, run)
    assert app.Selection.Font.Bold is True

    app.Selection.Start = app.Selection.End = 12
    with pytest.raises(HybridWordError, match="caret moved outside"):
        adapter.resume_run(context, lease, run)
