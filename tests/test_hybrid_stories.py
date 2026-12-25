from types import SimpleNamespace

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from autotype.hybrid_input import load_hybrid_plan
from autotype.hybrid_model import PageField
from autotype.hybrid_word import HybridWordAdapter, HybridWordError


def add_simple_field(p, code):
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), code)
    field.append(p.add_run("999")._r)
    p._p.append(field)


def add_marker(p, kind):
    node = OxmlElement("w:fldChar")
    node.set(qn("w:fldCharType"), kind)
    p.add_run()._r.append(node)


def test_content_control_page_number_ignores_cached_result(tmp_path):
    doc = Document()
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    section.footer_distance = Pt(36)
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = 1
    add_marker(p, "begin")
    for piece in (" PA", r"GE \* MERGEFORMAT "):
        code = OxmlElement("w:instrText")
        code.text = piece
        p.add_run()._r.append(code)
    add_marker(p, "separate")
    p.add_run("2")
    add_marker(p, "end")
    control = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    content.append(p._p)
    control.append(content)
    footer._element.append(control)
    footer.add_paragraph()
    doc.save(tmp_path / "wrapped.docx")
    plan = load_hybrid_plan(tmp_path / "wrapped.docx")
    assert not plan.unsupported
    assert plan.stories.first_page and plan.stories.footer_distance == 36
    assert plan.stories.field_count == 1
    story, = plan.stories.items
    assert (story.location, story.variant) == ("footer", "default")
    p, trailing = story.paragraphs
    assert p.alignment == 1 and not trailing.runs
    assert len(p.runs) == 1 and p.runs[0].kind == "PAGE" and not p.runs[0].text


def test_footer_mark_inherits_theme_font_independently_of_number(tmp_path):
    doc = Document()
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    add_simple_field(p, "PAGE")
    p._p.find(".//" + qn("w:r")).get_or_add_rPr().get_or_add_rFonts().set(qn("w:ascii"), "Arial")
    footer.add_paragraph()
    fonts = doc.styles["Normal"].element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:asciiTheme"), "minorHAnsi")
    path = tmp_path / "theme.docx"
    doc.save(path)
    story, = load_hybrid_plan(path).stories.items
    field, trailing = story.paragraphs
    assert field.runs[0].font_name == "Arial"
    assert field.mark.font_name == trailing.mark.font_name == "Cambria"


def test_variants_text_fields_and_start_number(tmp_path):
    doc = Document()
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    doc.settings.odd_and_even_pages_header_footer = True
    section.header.paragraphs[0].add_run("Report").bold = True
    section.even_page_header.paragraphs[0].text = "Even"
    section.first_page_footer.paragraphs[0].text = "Cover"
    p = section.footer.paragraphs[0]
    p.add_run("Page ")
    add_simple_field(p, r"PAGE \* roman")
    p.add_run(" of ")
    add_simple_field(p, "NUMPAGES")
    numbering = OxmlElement("w:pgNumType")
    numbering.set(qn("w:start"), "4")
    numbering.set(qn("w:fmt"), "lowerRoman")
    section._sectPr.append(numbering)
    doc.save(tmp_path / "variants.docx")
    stories = load_hybrid_plan(tmp_path / "variants.docx").stories
    assert stories.start == 4 and stories.numbering == "lowerRoman"
    assert stories.even_pages and stories.first_page
    runs = {(s.location, s.variant): s.paragraphs[0].runs for s in stories.items}
    assert runs["header", "default"][0].bold
    assert runs["header", "even"][0].text == "Even"
    assert runs["footer", "first"][0].text == "Cover"
    plain, page, middle, total = runs["footer", "default"]
    assert (plain.text, middle.text) == ("Page ", " of ")
    assert isinstance(page, PageField) and page.number_format == "roman"
    assert total.kind == "NUMPAGES"


@pytest.mark.parametrize("kind", ["unknown", "unclosed", "nested", "table", "sections"])
def test_unsupported_stories_block_before_live_run(tmp_path, kind):
    doc = Document()
    footer = doc.sections[0].footer
    if kind == "unknown":
        add_simple_field(footer.paragraphs[0], "DATE")
    elif kind == "unclosed":
        add_marker(footer.paragraphs[0], "begin")
    elif kind == "nested":
        p = footer.paragraphs[0]
        add_simple_field(p, "PAGE")
        add_simple_field(p, "NUMPAGES")
        p._p[-2].append(p._p[-1])
    elif kind == "table":
        footer.add_table(1, 1, Pt(200))
    else:
        footer.paragraphs[0].text = "Section one"
        doc.add_section()
    doc.save(tmp_path / "unsupported.docx")
    with pytest.raises(ValueError, match="headers/footers"):
        load_hybrid_plan(tmp_path / "unsupported.docx").require_supported()


def test_existing_document_not_overwritten():
    context = SimpleNamespace(document=SimpleNamespace(Path="existing"))
    with pytest.raises(HybridWordError, match="new blank"):
        HybridWordAdapter().prepare_page_stories(context, None)
