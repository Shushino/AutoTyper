"""Excel M1. Play literal cells in sheet order, leaving calculations intact."""
from .relationships import ordered_parts, related_parts


def string_nodes(container):
    if container is None:
        return []
    return [node for node in container.findall("{*}t") + container.findall("./{*}r/{*}t")
            if node.text]


class Excel:
    main = "xl/workbook.xml"
    extension = ".xlsx"

    @classmethod
    def collect(cls, package, names, read):
        workbook = read(cls.main, editable=False)
        links = related_parts(cls.main, names, read)
        strings = []
        for kind, name in links.values():
            if kind == "sharedStrings":
                strings = [string_nodes(item) for item in read(name).findall("{*}si")]
        for kind, path in ordered_parts(workbook, "./{*}sheets/{*}sheet", links):
            if kind == "chartsheet":
                continue
            if kind != "worksheet":
                raise ValueError(f"Unsupported sheet type {kind}")
            sheet = read(path)
            for cell in sheet.iterfind("./{*}sheetData/{*}row/{*}c"):
                if cell.find("{*}f") is not None:
                    continue
                kind = cell.get("t", "n")
                value = cell.find("{*}v")
                if kind == "inlineStr":
                    nodes = string_nodes(cell.find("{*}is"))
                elif value is None or not value.text:
                    continue
                elif kind == "s":
                    index = int(value.text)
                    if not 0 <= index < len(strings):
                        raise ValueError(f"Missing shared string at {cell.get('r')}")
                    nodes = strings[index]
                elif kind in {"n", "d", "str"}:
                    nodes = [value]
                else:
                    continue
                if nodes:
                    package.add_segment(nodes, True, "table")
