"""Read drawing labels without running linked or embedded applications."""
from .relationships import related_parts


def objects(package, path, names, read, location):
    for kind, part in related_parts(path, names, read).values():
        if kind == "drawing" and part not in package.drawings:
            package.drawings.add(part)
            objects(package, part, names, read, location)
            continue
        if kind in {"oleObject", "package"}:
            if part not in names:
                raise ValueError(f"Missing embedded object {part}")
            package.embedded.add(part)
        if kind not in {"chart", "diagramData"} or part in package.parts:
            continue
        root = read(part)
        for paragraph in root.iterfind(".//{*}p"):
            nodes = [n for n in paragraph.findall("./{*}r/{*}t") if n.text]
            if nodes:
                package.add_segment(nodes, True, kind, location)
        if kind == "chart":
            # Literal labels only. Leave linked series and caches untouched.
            for label in root.iterfind(".//{*}tx/{*}v"):
                if label.text:
                    package.add_segment([label], True, kind, location)
            objects(package, part, names, read, location)
