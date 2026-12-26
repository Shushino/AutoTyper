from docx.oxml.ns import qn
from lxml import etree as ET
import re


STORY = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml")
STRICT = "{http://purl.oclc.org/ooxml/wordprocessingml/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
TEXT = {qn("w:t"), qn("m:t"), STRICT + "t", "{http://purl.oclc.org/ooxml/officeDocument/math}t"}
PARAGRAPHS = {qn("w:p"), STRICT + "p"}


class Word:
    main = "word/document.xml"
    extension = ".docx"

    @staticmethod
    def collect(package, names, read):
        for name in sorted(filter(STORY.fullmatch, names), key=lambda n: n != Word.main):
            root = read(name)
            if name == Word.main and not any(n.tag in {qn("w:body"), STRICT + "body"} for n in root):
                raise ValueError("Missing Word body")
            for nodes, boundary in _word_segments(root):
                package.add_segment(nodes, boundary, _word_context(nodes[0]))


def _story_runs(root):
    # Word stores alternative representations of the same drawing. Keep
    # inactive branches intact but count and play only one representation.
    ignored = set()
    for group in root.iter(MC + "AlternateContent"):
        chosen = next((branch for branch in group.iterchildren(MC + "Choice")
                       if any(n.tag in TEXT and n.text for n in branch.iter())), None)
        if chosen is None:
            chosen = group.find(MC + "Fallback")
        ignored.update(child for child in group if child is not chosen)

    runs, last = [], {}
    for node in root.iter():
        if node.tag not in TEXT or not node.text:
            continue
        parents = list(node.iterancestors())
        if ignored.intersection(parents):
            continue
        paragraph = next((p for p in parents if p.tag in PARAGRAPHS), None)
        if paragraph is not None:
            runs.append((node, paragraph))
            last[paragraph] = node
    for node, paragraph in runs:
        yield node, node is last[paragraph]


def _word_segments(root):
    """Join text split by run formatting, never across objects or fields."""
    eligible = dict(_story_runs(root))
    group = []
    barriers = {"p", "drawing", "object", "pict", "br", "cr", "tab", "fldChar",
                "instrText", "sym", "AlternateContent", "footnoteReference", "endnoteReference"}
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        if group and (ET.QName(node).localname in barriers or
                      (node in eligible and (node.tag != group[-1].tag or
                       node.tag in {qn("m:t"), "{http://purl.oclc.org/ooxml/officeDocument/math}t"}))):
            yield group, eligible[group[-1]]
            group = []
        if node in eligible:
            group.append(node)
            if eligible[node]:
                yield group, True
                group = []
    if group:
        yield group, eligible[group[-1]]


def _word_context(node):
    if node.text.lower().startswith(("http://", "https://", "www.")):
        return "url"
    if node.tag not in {qn("w:t"), STRICT + "t"}:
        return "equation"
    for parent in node.iterancestors():
        if parent.tag in PARAGRAPHS:
            style = parent.find("./{*}pPr/{*}pStyle")
            if style is not None:
                name = next(iter(style.attrib.values()), "").lower()
                if name.startswith(("heading", "title", "chapter")):
                    return "heading"
                if name.startswith(("bibliography", "reference")):
                    return "reference"
        if ET.QName(parent).localname == "tc":
            return "table"
    return "body"


