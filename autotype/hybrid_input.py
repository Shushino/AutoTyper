"""DOCX parsing for the experimental hybrid target; independent of DocumentContent."""

from __future__ import annotations

import math
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field, replace
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.dml import MSO_COLOR_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Length
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .input import _ListTemplate, _build_list_templates, _explicit_list_spec
from .hybrid_model import (
    HybridCell, HybridDocumentPlan, HybridInlineImage, HybridListSpec, HybridParagraph, HybridRun, HybridTable,
    HybridUnsupported, HybridTOC, HybridPageBreak, PageLayout, PicturePlacement,
    PageField, PageStory, PageStories,
)


class HybridInputError(ValueError):
    pass


_BUILTIN_STYLES = {"Normal", *(f"Heading {number}" for number in range(1, 10))}
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
_MAX_IMAGE_BYTES = 64 * 1024 * 1024


@dataclass(frozen=True, slots=True)
class _ImagePart:
    name: str
    data: bytes


class _ImageCatalog:
    """Resolve document.xml image relationships without extracting the ZIP."""

    def __init__(self, source: Path) -> None:
        self.parts: dict[str, _ImagePart] = {}
        try:
            with zipfile.ZipFile(source) as archive:
                rels_name = "word/_rels/document.xml.rels"
                names = set(archive.namelist())
                if rels_name not in names:
                    return
                root = ET.fromstring(archive.read(rels_name))
                for relationship in root.findall(f"{{{_REL_NS}}}Relationship"):
                    rid = relationship.get("Id")
                    if not rid or relationship.get("Type") != _IMAGE_REL:
                        continue
                    target = relationship.get("Target")
                    if not target or relationship.get("TargetMode") == "External":
                        continue
                    member = (
                        posixpath.normpath(target.lstrip("/"))
                        if target.startswith("/")
                        else posixpath.normpath(posixpath.join("word", target))
                    )
                    if not member.startswith("word/") or ".." in member.split("/"):
                        continue
                    if member not in names:
                        continue
                    info = archive.getinfo(member)
                    if info.file_size > _MAX_IMAGE_BYTES:
                        continue
                    self.parts[rid] = _ImagePart(member, archive.read(member))
        except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise HybridInputError("Could not inspect the DOCX image relationships.") from exc

    def resolve(self, rid: str) -> _ImagePart | None:
        return self.parts.get(rid)


@dataclass(slots=True)
class _ListGroupTracker:
    """Assigns logical list groups; explicit numId groups survive interruptions."""

    templates_by_num_id: dict[int, _ListTemplate]
    next_group_id: int = 0
    active_kind: str | None = None
    groups_by_num_id: dict[int, int] = field(default_factory=dict)
    occurrences_by_num_id: dict[int, int] = field(default_factory=dict)

    def spec_for(self, paragraph: Paragraph, unsupported: list[HybridUnsupported]) -> HybridListSpec | None:
        num_id = _explicit_num_id(paragraph)
        if num_id is None:
            return self._style_group(paragraph)
        if num_id == 0:
            # OOXML uses numId 0 to remove numbering from a paragraph explicitly.
            self.break_group()
            return None
        resolved = _explicit_list_spec(paragraph, self.templates_by_num_id)
        if resolved is None:
            unsupported.append(
                HybridUnsupported("numbering", f"direct paragraph numbering (numId {num_id}) could not be resolved")
            )
            self.break_group()
            return None
        _key, _template, level, definition = resolved
        if level > 0:
            unsupported.append(
                HybridUnsupported("nested list", "numbering deeper than the first list level is not supported")
            )
            self.break_group()
            return None
        group_id = self.groups_by_num_id.get(num_id)
        if group_id is None:
            group_id = self._fresh_group_id()
            self.groups_by_num_id[num_id] = group_id
        self.active_kind = None
        if definition.num_fmt == "bullet":
            return HybridListSpec("bullet", group_id)
        count = self.occurrences_by_num_id.get(num_id, 0) + 1
        self.occurrences_by_num_id[num_id] = count
        return HybridListSpec("number", group_id, definition.start + count - 1)

    def _style_group(self, paragraph: Paragraph) -> HybridListSpec | None:
        kind = _list_kind(paragraph)
        if kind is None:
            self.break_group()
            return None
        if kind != self.active_kind:
            self.active_kind = kind
            self.next_group_id += 1
        return HybridListSpec(kind, self.next_group_id)

    def _fresh_group_id(self) -> int:
        self.next_group_id += 1
        return self.next_group_id

    def break_group(self) -> None:
        self.active_kind = None


def _explicit_num_id(paragraph: Paragraph) -> int | None:
    """Return the paragraph's direct numbering id, or None when it has no numPr.

    A present-but-unreadable numId yields -1 so the caller can fail closed
    instead of silently typing the paragraph as plain text.
    """
    p_pr = paragraph._p.pPr
    if p_pr is None or p_pr.numPr is None:
        return None
    num_id_element = p_pr.numPr.numId
    if num_id_element is None:
        return -1
    try:
        return int(num_id_element.val)
    except (TypeError, ValueError):
        return -1


def _measurement_to_points(value) -> float | None:
    """Convert python-docx Length values to Word's point units."""
    if value is None:
        return None
    if isinstance(value, Length):
        return float(value.pt)
    if isinstance(value, (int, float)):
        return float(value)
    return None


def _toc_instruction(element) -> str | None:
    # Ignore cached page numbers and nested PAGEREF fields.
    pieces = []
    for node in element.iter():
        if node.tag == qn("w:instrText"):
            pieces.append(node.text or "")
        elif node.tag == qn("w:fldSimple"):
            pieces.append(node.get(qn("w:instr"), ""))
        elif node.tag == qn("w:fldChar") and node.get(qn("w:fldCharType")) == "separate":
            break
    code = "".join(pieces).strip()
    return code if re.match(r"^TOC\b", code, re.I) else None


def _field_depth(element, depth=0):
    for marker in element.iter(qn("w:fldChar")):
        kind = marker.get(qn("w:fldCharType"))
        if kind == "begin":
            depth += 1
        elif kind == "end":
            depth -= 1
    return depth


def load_hybrid_plan(path: Path) -> HybridDocumentPlan:
    source = path.expanduser()
    if not source.is_file():
        raise HybridInputError(f"Hybrid mode requires an existing .docx file: {source}")
    if source.suffix.lower() != ".docx":
        raise HybridInputError("Hybrid mode accepts an existing .docx file only; TXT and plain text are unsupported.")
    try:
        from .storage import check_archive
        with zipfile.ZipFile(source) as archive:
            check_archive(archive)
        document = Document(str(source))
    except Exception as exc:
        raise HybridInputError(f"Could not read hybrid DOCX input: {source}") from exc

    unsupported: list[HybridUnsupported] = []
    warnings: list[HybridUnsupported] = []
    image_catalog = _ImageCatalog(source)
    stories = None
    try:
        stories = _page_stories(document)
    except ValueError as exc:
        unsupported.append(HybridUnsupported("headers/footers", str(exc)))

    blocks = []
    templates_by_num_id, _templates_by_style_id = _build_list_templates(document)
    list_groups = _ListGroupTracker(templates_by_num_id)
    toc_depth = 0
    for child in document.element.body.iterchildren():
        if toc_depth:
            if child.tag != qn("w:p"):
                raise HybridInputError("Unclosed or structurally complex table of contents.")
            toc_depth = _field_depth(child, toc_depth)
            continue
        wrapped = child.tag == qn("w:sdt")
        if wrapped:
            content = child.find(qn("w:sdtContent"))
            if content is None:
                continue
            children = list(content.iterchildren(qn("w:p")))
            for index, entry in enumerate(children):
                if _toc_instruction(entry):
                    for heading in children[:index]:
                        blocks.append(_paragraph(Paragraph(heading, document), None, image_catalog, warnings))
                    child = entry
                    break
            else:
                _warn(warnings, "content control", "unsupported body content control skipped")
                continue
        if child.tag == qn("w:p"):
            code = _toc_instruction(child)
            if code:
                list_groups.break_group()
                if not wrapped:
                    toc_depth = _field_depth(child)
                levels = re.search(r'\\o\s+"?([1-9])-([1-9])', code, re.I)
                first, last = map(int, levels.groups()) if levels else (1, 3)
                if first > last or re.search(r"\\[acfbt]\b", code, re.I):
                    unsupported.append(HybridUnsupported("TOC", "only heading-based contents are supported"))
                else:
                    switches = set(re.findall(r"\\([hzu])\b", code.lower()))
                    blocks.append(HybridTOC(first, last, "h" in switches, "z" in switches, "u" in switches))
                continue
            paragraph = Paragraph(child, document)
            blocks.append(_paragraph(paragraph, list_groups.spec_for(paragraph, unsupported), image_catalog, warnings))
        elif child.tag == qn("w:tbl"):
            list_groups.break_group()
            table, findings = _table(Table(child, document), list_groups, image_catalog, warnings)
            unsupported.extend(findings)
            if table is not None:
                blocks.append(table)
            list_groups.break_group()
    if toc_depth:
        raise HybridInputError("Unclosed table of contents field.")
    layout = None
    if len(document.sections) > 1:
        _warn(warnings, "sections", "section breaks and per-section page layouts are not reproduced")
    # Scan once per type so repeated references don't flood the terminal.
    for tag, kind, detail in (
        ("w:altChunk", "embedded content", "imported document content is skipped"),
        ("w:ins", "tracked changes", "tracked insertions may be omitted"),
        ("w:moveTo", "tracked changes", "moved text may be omitted"),
        ("w:footnoteReference", "footnotes", "footnote markers and text are skipped"),
        ("w:endnoteReference", "endnotes", "endnote markers and text are skipped"),
        ("w:fldSimple", "fields", "simple body fields are skipped"),
        ("w:sym", "symbols", "font-specific symbols are skipped"),
        ("m:oMath", "equations", "Word equations are skipped"),
    ):
        if document.element.body.find(".//" + qn(tag)) is not None:
            _warn(warnings, kind, detail)
    if document.element.body.xpath(".//w:p/w:sdt"):
        _warn(warnings, "content control", "inline content controls are skipped")
    if len(document.sections) == 1:
        section = document.sections[0]
        values = (section.page_width, section.page_height, section.top_margin,
                  section.bottom_margin, section.left_margin, section.right_margin)
        if all(v is not None for v in values):
            layout = PageLayout(*(v.pt for v in values))
    return HybridDocumentPlan(source.resolve(), tuple(blocks), tuple(unsupported), tuple(warnings), layout, stories)


def _page_field(code, formatting):
    # Parse an allowlist. Never pass source field instructions to Word.
    parts = code.split()
    if not parts or parts[0].upper() not in {"PAGE", "NUMPAGES", "SECTIONPAGES"}:
        raise ValueError("only PAGE, NUMPAGES and SECTIONPAGES fields are supported")
    number_format = ""
    for i in range(1, len(parts), 2):
        if parts[i] != r"\*" or i + 1 >= len(parts):
            raise ValueError("unsupported page field switch")
        switch = parts[i + 1]
        if switch.upper() in {"MERGEFORMAT", "CHARFORMAT"}:
            continue
        if switch not in {"Arabic", "ROMAN", "roman", "ALPHABETIC", "alphabetic"}:
            raise ValueError("unsupported page field format")
        number_format = switch
    return PageField("", kind=parts[0].upper(), number_format=number_format, **formatting)


def _story_runs(paragraph):
    code = None
    cached = False
    for node in paragraph._p.iter():
        if node.tag == qn("w:fldSimple"):
            if (code is not None or next(node.iterancestors(qn("w:fldSimple")), None) is not None
                    or node.find(".//" + qn("w:fldChar")) is not None):
                raise ValueError("nested page field")
            run = next(node.iter(qn("w:r")), None)
            yield _page_field(node.get(qn("w:instr"), ""),
                              _typography(paragraph, Run(run, paragraph) if run is not None else None))
        if node.tag != qn("w:r") or next(node.iterancestors(qn("w:fldSimple")), None) is not None:
            continue
        fmt = _typography(paragraph, Run(node, paragraph))
        for item in node:
            if item.tag == qn("w:fldChar"):
                kind = item.get(qn("w:fldCharType"))
                if kind == "begin" and code is None:
                    code, cached = [], False
                elif kind == "separate" and code is not None and not cached:
                    cached = True
                elif kind == "end" and code is not None:
                    yield _page_field("".join(code), fmt)
                    code = None
                else:
                    raise ValueError("nested or malformed page field")
            elif item.tag == qn("w:instrText"):
                if code is None or cached:
                    raise ValueError("malformed page field instruction")
                code.append(item.text or "")
            elif code is None:
                if item.tag == qn("w:t"):
                    yield HybridRun(item.text or "", **fmt)
                elif item.tag in (qn("w:tab"), qn("w:br"), qn("w:cr")):
                    yield HybridRun("\t" if item.tag == qn("w:tab") else "\v", **fmt)
    if code is not None:
        raise ValueError("unterminated page field")


def _story_mark(paragraph, document, theme):
    """A blank line below a page field contributes its own font metrics."""
    mark = _paragraph_mark(paragraph)
    if mark.font_name or not theme:
        return mark
    sources = list(_styles(paragraph.style))
    for props in [paragraph._p.find(f"{qn('w:pPr')}/{qn('w:rPr')}"),
                  *(s.element.find(qn("w:rPr")) for s in sources),
                  document.styles.element.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}")]:
        fonts = props.find(qn("w:rFonts")) if props is not None else None
        if fonts is None:
            continue
        key = fonts.get(qn("w:asciiTheme"))
        if key or fonts.get(qn("w:ascii")):
            return replace(mark, font_name=theme.get(key) or fonts.get(qn("w:ascii")))
    return mark


def _theme_fonts(document):
    for rel in document.part.rels.values():
        if rel.reltype == RT.THEME and not rel.is_external:
            try:
                root = ET.fromstring(rel.target_part.blob)
            except ET.ParseError:
                return {}
            result = {}
            for family in ("major", "minor"):
                latin = root.find(f".//{qn('a:fontScheme')}/{qn('a:' + family + 'Font')}/{qn('a:latin')}")
                if latin is not None and latin.get("typeface"):
                    for suffix in ("Ascii", "HAnsi"):
                        result[family + suffix] = latin.get("typeface")
            return result
    return {}


def _page_stories(document):
    if len(document.sections) != 1:
        if any(s._sectPr.xpath("./w:headerReference|./w:footerReference|./w:pgNumType")
               for s in document.sections):
            raise ValueError("multi-section headers, footers and page numbering are unsupported")
        return None
    section = document.sections[0]
    theme = _theme_fonts(document)
    first = section.different_first_page_header_footer
    even = document.settings.odd_and_even_pages_header_footer
    items = []
    for variant, prefix, enabled in (("default", "", True), ("first", "first_page_", first),
                                     ("even", "even_page_", even)):
        if not enabled:
            continue
        for location in ("header", "footer"):
            story = getattr(section, prefix + location)
            if story.is_linked_to_previous:
                continue
            root = story._element
            if any(root.find(".//" + qn("w:" + tag)) is not None
                   for tag in ("tbl", "drawing", "pict", "object", "altChunk", "txbxContent")):
                raise ValueError(f"unsupported picture, table or object in {variant} {location}")
            paragraphs = []
            for element in root.iter(qn("w:p")):
                paragraph = Paragraph(element, story)
                paragraphs.append(replace(_paragraph(paragraph), runs=tuple(_story_runs(paragraph)),
                                          mark=_story_mark(paragraph, document, theme), style_name=None))
            if any(p.runs for p in paragraphs):
                items.append(PageStory(location, variant, tuple(paragraphs)))
    numbering = section._sectPr.find(qn("w:pgNumType"))
    if not items and numbering is None:
        return None
    style, start = "decimal", None
    if numbering is not None:
        style = numbering.get(qn("w:fmt"), "decimal")
        if style not in {"decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"}:
            raise ValueError("unsupported section page number format")
        if numbering.get(qn("w:start")) is not None:
            start = int(numbering.get(qn("w:start")))
            if not 0 <= start <= 32767:
                raise ValueError("invalid first page number")
    return PageStories(tuple(items), first, even, _measurement_to_points(section.header_distance),
                       _measurement_to_points(section.footer_distance), start, style)


def _styles(style):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def _first(sources, name):
    for source in sources:
        value = getattr(source, name)
        if value is not None:
            return value
    return None


def _font_setting(sources, tag, attr):
    for source in sources:
        node = source._element.find(f"{qn('w:rPr')}/{qn(tag)}")
        if node is not None:
            return node.get(qn(attr))
    return None


def _typography(paragraph, run=None):
    sources = list(_styles(paragraph.style))
    if run is not None:
        sources = [run, *_styles(run.style), *sources]
    fonts = [source.font for source in sources]
    kern = _font_setting(sources, "w:kern", "w:val")
    ligatures = _font_setting(sources, "w14:ligatures", "w14:val")
    color = next((_font_color_to_rgb(s) for s in sources if s.font.color.type is not None), None)
    return dict(
        kerning=int(kern) / 2 if kern and kern.isdigit() else None,
        ligatures={"none": 0, "standard": 1, "contextual": 2, "standardContextual": 3,
                   "all": 15}.get(ligatures),
        bold=bool(_first(fonts, "bold")), italic=bool(_first(fonts, "italic")),
        underline=bool(_first(fonts, "underline")),
        font_name=_first(fonts, "name"), font_size=_font_size_to_points(_first(fonts, "size")),
        font_color=color, superscript=bool(_first(fonts, "superscript")),
        subscript=bool(_first(fonts, "subscript")), strikethrough=bool(_first(fonts, "strike")),
    )


def _paragraph_mark(paragraph):
    # Empty lines take their height from the paragraph mark's own run properties.
    values = _typography(paragraph)
    props = paragraph._p.find(f"{qn('w:pPr')}/{qn('w:rPr')}")
    if props is not None:
        font = props.find(qn("w:rFonts"))
        size = props.find(qn("w:sz"))
        if font is not None and font.get(qn("w:ascii")):
            values["font_name"] = font.get(qn("w:ascii"))
        if size is not None and size.get(qn("w:val"), "").isdigit():
            values["font_size"] = int(size.get(qn("w:val"))) / 2
    return HybridRun("", **values)


def _placement(anchor):
    if anchor.get("simplePos") in ("1", "true"):
        raise ValueError("simple positioning")
    axes = []
    for axis, supported in (("H", ("page", "margin", "column", "character")),
                            ("V", ("page", "margin", "paragraph", "line"))):
        pos = anchor.find(qn("wp:position" + axis))
        if pos is None or pos.get("relativeFrom") not in supported:
            raise ValueError("unsupported position reference")
        offset = pos.findtext(qn("wp:posOffset"))
        if offset is None or abs(int(offset)) > 2147483647:
            raise ValueError("missing or invalid position offset")
        axes.append((pos.get("relativeFrom"), int(offset)))
    wrap = next((name for name in ("None", "Square", "TopAndBottom")
                 if anchor.find(qn("wp:wrap" + name)) is not None), None)
    if not wrap:
        raise ValueError("unsupported wrapping")
    side = anchor.find(qn("wp:wrap" + wrap)).get("wrapText", "bothSides")
    if side not in ("bothSides", "left", "right", "largest"):
        raise ValueError("unsupported wrap side")
    if wrap == "None":
        wrap = "Behind" if anchor.get("behindDoc") in ("1", "true") else "Front"
    distances = tuple(int(anchor.get("dist" + key, "0")) for key in "TBLR")
    if any(distance < 0 or distance > 2147483647 for distance in distances):
        raise ValueError("invalid wrap distance")
    return PicturePlacement(
        axes[0][0], axes[1][0], axes[0][1], axes[1][1], wrap, side,
        distances,
        anchor.get("allowOverlap", "1") in ("1", "true"), anchor.get("locked") in ("1", "true"),
    )


def _paragraph(
    paragraph: Paragraph,
    list_spec: HybridListSpec | None = None,
    image_catalog: _ImageCatalog | None = None,
    warnings: list[HybridUnsupported] | None = None,
) -> HybridParagraph:
    style_name = getattr(paragraph.style, "name", None)
    if style_name not in _BUILTIN_STYLES:
        style_name = None
    formats = [paragraph.paragraph_format, *(s.paragraph_format for s in _styles(paragraph.style))]
    def setting(name):
        return _first(formats, name)
    runs: list[HybridRun | HybridInlineImage | HybridPageBreak] = []
    # Word shapes adjacent segments separately at editing boundaries. Keep
    # only the transitions, never the source document's editing identifiers.
    previous = None
    span = 0
    for child in paragraph._p.iterchildren():
        if child.tag != qn("w:r"):
            if child.tag == qn("w:hyperlink"):
                for run_element in child.iterchildren(qn("w:r")):
                    _append_run_items(paragraph, run_element, runs, image_catalog, warnings)
            continue
        revision = child.get(qn("w:rsidR"))
        if revision != previous:
            span = (span % 2 + 1) if revision else 0
            previous = revision
        start = len(runs)
        _append_run_items(paragraph, child, runs, image_catalog, warnings)
        if span:
            for i in range(start, len(runs)):
                if isinstance(runs[i], HybridRun):
                    runs[i] = replace(runs[i], layout_span=span)
    if span and all(isinstance(r, HybridRun) and r.layout_span == span for r in runs):
        runs = [replace(r, layout_span=0) for r in runs]
    if not runs and list_spec is not None:
        # An empty numbered/bulleted paragraph must not become a visible empty
        # bullet in the destination document.
        list_spec = None
    spacing = setting("line_spacing")
    return HybridParagraph(
        runs=tuple(runs),
        style_name=style_name,
        alignment=setting("alignment"),
        left_indent=_measurement_to_points(setting("left_indent")),
        first_line_indent=_measurement_to_points(setting("first_line_indent")),
        right_indent=_measurement_to_points(setting("right_indent")),
        line_spacing=spacing.pt if isinstance(spacing, Length) else None,
        line_spacing_multiple=spacing if isinstance(spacing, float) and spacing > 0 else None,
        page_break_before=setting("page_break_before"),
        space_before=_measurement_to_points(setting("space_before")),
        space_after=_measurement_to_points(setting("space_after")),
        keep_next=setting("keep_with_next"), keep_together=setting("keep_together"),
        mark=_paragraph_mark(paragraph) if not runs else None,
        list_spec=list_spec,
    )


def _append_run_items(
    paragraph: Paragraph,
    run_element,
    output: list[HybridRun | HybridInlineImage | HybridPageBreak],
    image_catalog: _ImageCatalog | None,
    warnings: list[HybridUnsupported] | None,
) -> None:
    run = Run(run_element, paragraph)
    base = _typography(paragraph, run)
    text_buffer: list[str] = []

    def flush_text() -> None:
        if text_buffer:
            output.append(HybridRun("".join(text_buffer), **base))
            text_buffer.clear()

    for child in run_element.iterchildren():
        if child.tag == qn("w:drawing"):
            flush_text()
            inline = child.find(f"{{{_WP_NS}}}inline")
            anchor = child.find(f"{{{_WP_NS}}}anchor")
            placement = None
            if inline is None and anchor is not None:
                if next(paragraph._p.iterancestors(qn("w:tc")), None) is not None or anchor.find(
                    ".//{http://schemas.openxmlformats.org/drawingml/2006/picture}pic"
                ) is None:
                    _warn(warnings, "floating image", "only body pictures outside table cells are supported")
                    continue
                try:
                    placement = _placement(anchor)
                except ValueError as exc:
                    _warn(warnings, "floating image", f"skipped: {exc}")
                    continue
                inline = anchor
            if inline is None:
                _warn(warnings, "drawing", "unsupported drawing is skipped")
                continue
            if image_catalog is None:
                _warn(warnings, "image", "image catalog is unavailable; image is skipped")
                continue
            blip = inline.find(f".//{{{_A_NS}}}blip")
            rid = blip.get(f"{{{_R_NS}}}embed") if blip is not None else None
            if not rid:
                _warn(warnings, "linked image", "external or missing image relationship is skipped")
                continue
            part = image_catalog.resolve(rid)
            extent = inline.find(f"{{{_WP_NS}}}extent")
            try:
                width = int(extent.get("cx")) if extent is not None else 0
                height = int(extent.get("cy")) if extent is not None else 0
            except (TypeError, ValueError):
                width = height = 0
            if part is None or width <= 0 or height <= 0:
                _warn(warnings, "image", "missing image data or invalid dimensions; image is skipped")
                continue
            output.append(HybridInlineImage(part.name, part.data, width, height, placement))
        elif child.tag == qn("w:pict"):
            flush_text()
            _warn(warnings, "drawing", "legacy VML drawing is skipped")
        elif child.tag == qn("w:t"):
            text_buffer.append(child.text or "")
        elif child.tag == qn("w:tab"):
            text_buffer.append("\t")
        elif child.tag == qn("w:br") and child.get(qn("w:type")) == "page":
            flush_text()
            output.append(HybridPageBreak())
        elif child.tag in {qn("w:br"), qn("w:cr")}:
            text_buffer.append("\n")
        elif child.tag in {qn("w:noBreakHyphen"), qn("w:softHyphen")}:
            text_buffer.append("\u2011" if child.tag == qn("w:noBreakHyphen") else "\u00ad")
    flush_text()


def _warn(warnings: list[HybridUnsupported] | None, kind: str, detail: str) -> None:
    if warnings is not None:
        warnings.append(HybridUnsupported(kind, detail))


def _font_size_to_points(value) -> float | None:
    if not isinstance(value, Length):
        return None
    points = float(value.pt)
    if not math.isfinite(points) or points <= 0:
        return None
    return points


def _font_color_to_rgb(run) -> int | None:
    color = run.font.color
    if color.type != MSO_COLOR_TYPE.RGB:
        return None
    rgb = color.rgb
    if rgb is None or len(rgb) != 3 or any(not isinstance(channel, int) or not 0 <= channel <= 255 for channel in rgb):
        return None
    return (rgb[0] << 16) | (rgb[1] << 8) | rgb[2]


def _list_kind(paragraph: Paragraph) -> str | None:
    name = getattr(paragraph.style, "name", "").lower()
    if name.startswith("list bullet"):
        return "bullet"
    if name.startswith("list number"):
        return "number"
    return None


def _table(
    table: Table,
    list_groups: _ListGroupTracker,
    image_catalog: _ImageCatalog,
    warnings: list[HybridUnsupported],
) -> tuple[HybridTable | None, list[HybridUnsupported]]:
    findings: list[HybridUnsupported] = []
    rows: list[tuple[HybridCell, ...]] = []
    width = None
    for row in table.rows:
        current: list[HybridCell] = []
        if width is None:
            width = len(row.cells)
        elif width != len(row.cells):
            findings.append(HybridUnsupported("complex table", "non-rectangular table grid"))
        for cell in row.cells:
            properties = cell._tc.tcPr
            if properties is not None and (
                properties.find(qn("w:gridSpan")) is not None or properties.find(qn("w:vMerge")) is not None
            ):
                findings.append(HybridUnsupported("merged table", "merged cells are not supported"))
                continue
            if cell.tables:
                findings.append(HybridUnsupported("nested table", "nested tables are not supported"))
            list_groups.break_group()
            paragraphs = tuple(
                _paragraph(item, list_groups.spec_for(item, findings), image_catalog, warnings)
                for item in cell.paragraphs
            )
            list_groups.break_group()
            if len(paragraphs) > 1:
                findings.append(HybridUnsupported("multi-paragraph cell", "only one paragraph per table cell is supported"))
            if any(isinstance(item, HybridPageBreak) for p in paragraphs for item in p.runs):
                findings.append(HybridUnsupported("page break", "manual page breaks inside cells are unsupported"))
            current.append(HybridCell(paragraphs, cell.vertical_alignment))
        rows.append(tuple(current))
    if findings:
        return None, findings
    widths = tuple(_measurement_to_points(cell.width) for cell in table.rows[0].cells) if table.rows else ()
    keep_rows = tuple(bool(row._tr.xpath("./w:trPr/w:cantSplit[not(@w:val='0' or @w:val='false' or @w:val='off')]"))
                      for row in table.rows)
    return HybridTable(tuple(rows), widths, table.alignment, not table.autofit, keep_rows), findings
