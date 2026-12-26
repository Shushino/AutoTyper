"""PowerPoint M1. Play slide paragraphs and notes in presentation order."""
from lxml import etree as ET

from .relationships import ordered_parts, related_parts


def paragraphs(root, notes=False):
    # A paragraph may span several runs with distinct formatting.
    for para in root.iterfind(".//{*}p"):
        if ET.QName(para).namespace not in {
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://purl.oclc.org/ooxml/drawingml/main",
        }:
            continue
        if notes:
            shape = next((p for p in para.iterancestors() if ET.QName(p).localname == "sp"), None)
            if shape is not None:
                placeholder = shape.find("./{*}nvSpPr/{*}nvPr/{*}ph")
                if placeholder is not None and placeholder.get("type") in {"sldNum", "sldImg", "hdr", "ftr", "dt"}:
                    continue
        nodes = []
        for run in para:
            if not isinstance(run.tag, str):
                continue
            tag = ET.QName(run).localname
            if tag == "r":
                nodes.extend(t for t in run.findall("{*}t") if t.text)
            elif tag in {"br", "fld"} and nodes:
                yield nodes
                nodes = []
        if nodes:
            yield nodes


class PowerPoint:
    main = "ppt/presentation.xml"
    extension = ".pptx"

    @classmethod
    def collect(cls, package, names, read):
        deck = read(cls.main, editable=False)
        links = related_parts(cls.main, names, read)
        for kind, path in ordered_parts(deck, "./{*}sldIdLst/{*}sldId", links):
            if kind != "slide":
                raise ValueError("Unexpected slide relationship")
            for nodes in paragraphs(read(path)):
                package.add_segment(nodes, True, "slide")
            for relation, part in related_parts(path, names, read).values():
                if relation == "notesSlide":
                    for nodes in paragraphs(read(part), notes=True):
                        package.add_segment(nodes, True, "notes")
