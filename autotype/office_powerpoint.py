"""PowerPoint playback in presentation order, including nested groups."""
from lxml import etree as ET

from .relationships import ordered_parts, related_parts
from .office_objects import objects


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


def shapes(root):
    tree = root.find("./{*}cSld/{*}spTree")
    if tree is None:
        yield root, "slide"
        return

    def walk(group):
        for child in group:
            if not isinstance(child.tag, str):
                continue
            if ET.QName(child).localname == "grpSp":
                yield from walk(child)
            else:
                ph = child.find("./{*}nvSpPr/{*}nvPr/{*}ph")
                title = ph is not None and ph.get("type") in {"title", "ctrTitle"}
                yield child, "title" if title else "slide"

    # Stable ordering keeps the author's shape order among peers.
    yield from sorted(walk(tree), key=lambda pair: pair[1] != "title")


class PowerPoint:
    main = "ppt/presentation.xml"
    extension = ".pptx"

    @classmethod
    def collect(cls, package, names, read):
        deck = read(cls.main, editable=False)
        links = related_parts(cls.main, names, read)
        slides = ordered_parts(deck, "./{*}sldIdLst/{*}sldId", links)
        for index, (kind, path) in enumerate(slides, 1):
            if kind != "slide":
                raise ValueError("Unexpected slide relationship")
            for shape, context in shapes(read(path)):
                for nodes in paragraphs(shape):
                    package.add_segment(nodes, True, context, f"Slide {index}")
            objects(package, path, names, read, f"Slide {index}")
            for relation, part in related_parts(path, names, read).values():
                if relation == "notesSlide":
                    for nodes in paragraphs(read(part), notes=True):
                        package.add_segment(nodes, True, "notes", f"Slide {index} notes")
