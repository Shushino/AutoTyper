from pathlib import Path
from types import SimpleNamespace

import pytest
from docx import Document
from docx.enum.text import WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from autotype.hybrid_input import load_hybrid_plan
from autotype.hybrid_model import HybridPageBreak, HybridRun, HybridTOC, HybridInlineImage, PicturePlacement
from autotype.hybrid_runner import _ResumeCheckedExecutor
from autotype.hybrid_word import HybridWordAdapter, HybridWordError


def test_style_chain_applies_properties_independently(tmp_path):
    doc = Document()
    base = doc.styles.add_style("Report", WD_STYLE_TYPE.PARAGRAPH)
    base.font.name = "Times New Roman"
    base.font.size = Pt(11)
    base.font.bold = True
    base.paragraph_format.space_after = Pt(10)
    base.paragraph_format.line_spacing = 2.0
    child = doc.styles.add_style("Cover", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = base
    child.paragraph_format.space_before = Pt(6)
    accent = doc.styles.add_style("Emphatic", WD_STYLE_TYPE.CHARACTER)
    accent.font.color.rgb = RGBColor(1, 2, 3)
    accent.font.size = Pt(13)
    p = doc.add_paragraph(style=child)
    p.paragraph_format.space_after = Pt(0)
    p.add_run("date")
    r = p.add_run("name", style=accent)
    r.bold = False
    doc.save(tmp_path / "styles.docx")
    parsed = load_hybrid_plan(tmp_path / "styles.docx").blocks[0]
    assert (parsed.space_before, parsed.space_after, parsed.line_spacing_multiple) == (6, 0, 2)
    first, second = parsed.runs
    assert first.font_name == "Times New Roman" and first.font_size == 11 and first.bold
    assert second.font_size == 13 and second.font_color == 0x010203 and not second.bold


def test_word_character_spacing_respects_explicit_zero_and_run_override(tmp_path):
    doc = Document()
    p = doc.add_paragraph("plain")
    override = p.add_run("override")
    for props, kern, ligatures in [
        (p.style.element.get_or_add_rPr(), "0", "none"),
        (override._r.get_or_add_rPr(), "3", "standardContextual"),
    ]:
        for prefix, name, value in [("w", "kern", kern), ("w14", "ligatures", ligatures)]:
            node = OxmlElement(f"{prefix}:{name}")
            node.set(qn(f"{prefix}:val"), value)
            props.append(node)
    path = tmp_path / "spacing.docx"
    doc.save(path)
    first, second = load_hybrid_plan(path).blocks[0].runs
    font = SimpleNamespace()
    adapter = HybridWordAdapter()
    adapter._apply_font(font, second)
    assert (font.Kerning, font.Ligatures) == (1.5, 3)
    adapter._apply_font(font, first)
    assert (font.Kerning, font.Ligatures) == (0, 0)


def test_table_geometry_and_row_breaks(tmp_path):
    doc = Document()
    table = doc.add_table(2, 2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.cell(0, 0).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for row, value in zip(table.rows, ["1", "0"]):
        node = OxmlElement("w:cantSplit")
        node.set(qn("w:val"), value)
        row._tr.get_or_add_trPr().append(node)
    path = tmp_path / "table.docx"
    doc.save(path)
    parsed = load_hybrid_plan(path).blocks[0]
    assert parsed.fixed_width and parsed.alignment == 1
    assert parsed.keep_rows == (True, False)
    assert parsed.rows[0][0].vertical_alignment == 1
    assert parsed.rows[1][0].vertical_alignment is None


def test_adjacent_edit_groups_preserve_only_layout_boundaries(tmp_path):
    doc = Document()
    p = doc.add_paragraph("One")
    for text, value in [(" two", "000000AB"), (" three", "000000AB"), (" four", "000000CD")]:
        p.add_run(text)._r.set(qn("w:rsidR"), value)
    p.add_run(" five")
    doc.add_paragraph().add_run("alone")._r.set(qn("w:rsidR"), "000000AB")
    path = tmp_path / "groups.docx"
    doc.save(path)
    first, second = load_hybrid_plan(path).blocks
    assert [r.layout_span for r in first.runs] == [0, 1, 1, 2, 0]
    assert "".join(r.text for r in first.runs) == p.text
    assert "000000AB" not in repr(first)
    assert second.runs[0].layout_span == 0


def test_finish_layout_checks_text_and_preserves_existing_styles(monkeypatch):
    adapter = HybridWordAdapter()
    monkeypatch.setattr(adapter, "revalidate", lambda context: None)
    ranges = [SimpleNamespace(Text=value, Font=SimpleNamespace(), Style=None)
              for value in ["changed", "two", "three", "four"]]
    created = []

    def lookup(name):
        if name.endswith("2"):
            return object()
        raise KeyError(name)

    def create(name, kind):
        assert kind == 2
        created.append(SimpleNamespace())
        return created[-1]

    styles = SimpleNamespace(Item=lookup, Add=create)
    doc = SimpleNamespace(Styles=styles, Range=lambda start, end: ranges[start])
    spans = [(i, i + len(text), HybridRun(text, bold=True, layout_span=group))
             for i, (text, group) in enumerate([("one", 1), ("two", 1), ("three", 1), ("four", 2)])]
    adapter.finish_layout(SimpleNamespace(document=doc, layout_spans=spans))
    assert len(created) == 1
    assert ranges[0].Style is ranges[3].Style is None
    assert ranges[1].Style is ranges[2].Style is created[0]
    assert ranges[1].Font.Bold and not created[0].QuickStyle


def test_page_setup_preserves_existing_document():
    doc = SimpleNamespace(Content=SimpleNamespace(End=20))
    assert not HybridWordAdapter().apply_page_layout(SimpleNamespace(document=doc), None)


@pytest.mark.parametrize("hidden", [True, False])
def test_floating_picture_restores_logical_caret(hidden):
    paragraphs = SimpleNamespace(Item=lambda _: SimpleNamespace(Range=SimpleNamespace(Start=10)))
    shape = SimpleNamespace(Anchor=SimpleNamespace(Start=10, Paragraphs=paragraphs),
                            WrapFormat=SimpleNamespace())
    doc = SimpleNamespace(ReadOnly=False, ProtectionType=-1, Content=SimpleNamespace(End=11),
                          Range=lambda a, b: SimpleNamespace(Text="" if hidden else "\r"))
    def add_picture(**options):
        assert not options["LinkToFile"]
        doc.Content.End += int(hidden)
        return SimpleNamespace(ConvertToShape=lambda: shape)
    doc.InlineShapes = SimpleNamespace(AddPicture=add_picture)
    selection = SimpleNamespace(Document=doc, Start=10, End=10, Information=lambda _: False,
                                StoryType=1, Range=SimpleNamespace(Paragraphs=paragraphs, Duplicate=object()))
    def set_range(start, end):
        selection.Start, selection.End = start, end
    selection.SetRange = set_range
    context = SimpleNamespace(document=doc, application=SimpleNamespace(Selection=selection))
    placement = PicturePlacement("column", "paragraph", 1219200, 256540, "Behind", "bothSides",
                                 (0, 0, 114300, 114300), True, False)
    picture = HybridInlineImage("logo.png", b"", 12700, 25400, placement)
    HybridWordAdapter().insert_floating_image(context, Path("logo.png"), picture)
    assert selection.Start == selection.End == 10 + int(hidden)
    assert (shape.Left, shape.Top, shape.WrapFormat.Type) == (96, 20.2, 5)
    assert (shape.Width, shape.Height) == (1, 2)


def test_floating_picture_offsets_and_warning(tmp_path):
    import base64
    from io import BytesIO
    pixel = BytesIO(base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
    ))
    doc = Document()
    p = doc.add_paragraph("before")
    anchor = p.add_run().add_picture(pixel)._inline
    anchor.tag = qn("wp:anchor")
    anchor.set("behindDoc", "1")
    for axis, reference, value in (("H", "column", "1219200"), ("V", "paragraph", "-25400")):
        pos = OxmlElement("wp:position" + axis)
        pos.set("relativeFrom", reference)
        offset = OxmlElement("wp:posOffset")
        offset.text = value
        pos.append(offset)
        anchor.append(pos)
    anchor.append(OxmlElement("wp:wrapNone"))
    p.add_run("after")
    path = tmp_path / "anchor.docx"
    doc.save(path)
    plan = load_hybrid_plan(path)
    assert plan.floating_count == 1 and plan.image_count == 0
    placement = plan.blocks[0].runs[1].placement
    assert (placement.left, placement.top, placement.wrap) == (1219200, -25400, "Behind")
    offset.text = "bad"
    doc.save(path)
    plan = load_hybrid_plan(path)
    assert plan.warnings and not plan.unsupported
    assert [r.text for r in plan.blocks[0].runs] == ["before", "after"]


def test_breaks_split_text_without_converting_line_breaks(tmp_path: Path):
    doc = Document()
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    r = p.add_run("first")
    r.add_break(WD_BREAK.PAGE)
    r.add_text("second\nthird")
    doc.save(tmp_path / "breaks.docx")
    plan = load_hybrid_plan(tmp_path / "breaks.docx")
    assert plan.page_break_count == 2
    assert plan.blocks[0].runs == (HybridRun("first"), HybridPageBreak(), HybridRun("second\nthird"))


def test_contents_control_keeps_title_and_skips_cached_entries(tmp_path: Path):
    doc = Document()
    control = OxmlElement("w:sdt")
    body = OxmlElement("w:sdtContent")
    control.append(body)
    doc.element.body.insert(0, control)
    body.append(doc.add_paragraph("Contents")._p)
    field = doc.add_paragraph()
    code = OxmlElement("w:instrText")
    code.text = r' TOC \o "2-4" \h '
    field.add_run()._r.append(code)
    body.append(field._p)
    body.append(doc.add_paragraph("stale page 58")._p)
    doc.add_heading("Actual", 2)
    doc.save(tmp_path / "toc.docx")
    plan = load_hybrid_plan(tmp_path / "toc.docx")
    assert plan.toc_count == 1
    assert plan.blocks[1] == HybridTOC(2, 4, True)
    assert plan.paragraph_count == 2
    assert plan.blocks[0].runs[0].text == "Contents"
    assert plan.blocks[2].runs[0].text == "Actual"


def test_unwrapped_toc_skips_nested_fields_and_stops_at_end(tmp_path):
    doc = Document()
    def marker(p, kind):
        field = OxmlElement("w:fldChar")
        field.set(qn("w:fldCharType"), kind)
        p.add_run()._r.append(field)

    p = doc.add_paragraph()
    marker(p, "begin")
    code = OxmlElement("w:instrText")
    code.text = " TOC "
    p.add_run()._r.append(code)
    marker(p, "separate")
    cached = doc.add_paragraph("cached")
    marker(cached, "begin")
    marker(cached, "end")
    marker(doc.add_paragraph(), "end")
    doc.add_heading("First chapter", 1)
    doc.save(tmp_path / "field.docx")
    plan = load_hybrid_plan(tmp_path / "field.docx")
    assert len(plan.blocks) == 2
    assert plan.blocks[1].runs[0].text == "First chapter"


def test_configure_contents_rebuilds_field_and_updates_links():
    field = SimpleNamespace(Code=SimpleNamespace(Text=' TOC \\o "1-3" '))
    toc = SimpleNamespace(
        Range=SimpleNamespace(Fields=SimpleNamespace(Item=lambda _: field)),
        UseHyperlinks=False,
    )
    toc.Update = lambda: setattr(toc, "UseHyperlinks", r"\h" in field.Code.Text)
    HybridWordAdapter._configure_contents(toc, HybridTOC(1, 3, True, True, True))
    assert field.Code.Text == r' TOC \o "1-3" \h \z \u '
    assert toc.UseHyperlinks


def test_contents_never_replaces_changed_text(monkeypatch):
    adapter = HybridWordAdapter()
    monkeypatch.setattr(adapter, "revalidate", lambda _: None)
    point = SimpleNamespace(Paragraphs=SimpleNamespace(Item=lambda _: SimpleNamespace(Range=SimpleNamespace(Text="changed\r"))))
    context = SimpleNamespace(document=SimpleNamespace(Range=lambda start, end: point))
    with pytest.raises(HybridWordError, match="reserved"):
        adapter.populate_contents(context, [(0, HybridTOC())])


def test_fast_run_checks_each_key_and_flushes_tail_and_resume():
    sent, batches, checks = [], [], []
    adapter = SimpleNamespace(
        observe_batch=lambda ctx, lease, text: batches.append(text),
        resume_run=lambda *args: batches.append("resume"),
    )
    resume = {"required": False}
    executor = _ResumeCheckedExecutor(
        SimpleNamespace(type_text=sent.append), adapter, None,
        SimpleNamespace(ensure_word_foreground=lambda: None), resume, object(), None,
        lambda: checks.append(True),
    )
    for char in "abcdefghijklmnopq":
        executor.type_text(char)
    resume["required"] = True
    executor.type_text("r")
    executor.flush()
    assert "".join(sent) == "abcdefghijklmnopqr"
    assert len(checks) == len(sent)
    assert batches == ["abcdefghijklmnop", "q", "resume", "r"]


def test_fast_run_stops_before_sending_to_another_window(monkeypatch):
    import win32gui

    adapter = HybridWordAdapter()
    context = SimpleNamespace(application=SimpleNamespace(ActiveWindow=SimpleNamespace(Hwnd=100)))
    sent = []
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: 101)
    executor = _ResumeCheckedExecutor(
        SimpleNamespace(type_text=sent.append), adapter, context, None,
        {"required": False}, object(), None, adapter.batch_guard(context),
    )
    with pytest.raises(HybridWordError, match="lost focus"):
        executor.type_text("x")
    assert not sent
