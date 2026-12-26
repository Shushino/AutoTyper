"""Excel playback in workbook order. Keep formula results separate from input."""
import re
from .relationships import ordered_parts, related_parts
from .office_objects import objects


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
        selector = "./{*}sheets/{*}sheet"
        for tab, (kind, path) in zip(workbook.findall(selector), ordered_parts(workbook, selector, links), strict=True):
            if kind == "chartsheet":
                objects(package, path, names, read, tab.get("name", path))
                continue
            if kind != "worksheet":
                raise ValueError(f"Unsupported sheet type {kind}")
            sheet = read(path)
            for address, cell in cells(sheet):
                location = f"{tab.get('name', path)}!{address}"
                formula = cell.find("{*}f")
                if formula is not None:
                    if formula.text:
                        package.add_segment([formula], True, "formula", location)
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
                    package.add_segment(nodes, True, "cell", location)
            name = tab.get("name", path)
            objects(package, path, names, read, name)
            for rule in sheet.iterfind("./{*}dataValidations/{*}dataValidation"):
                for field in ("formula1", "formula2"):
                    expr = rule.find("{*}" + field)
                    if expr is not None and expr.text:
                        package.add_segment([expr], True, "formula", name + " validation")
            for relation, part in related_parts(path, names, read).values():
                if relation == "table":
                    table = read(part)
                    for column in table.iterfind("./{*}tableColumns/{*}tableColumn"):
                        for tag in ("calculatedColumnFormula", "totalsRowFormula"):
                            expr = column.find("{*}" + tag)
                            if expr is not None and expr.text:
                                package.add_segment([expr], True, "formula", table.get("name", name))


def cells(sheet):
    row_number = 0
    for row in sheet.iterfind("./{*}sheetData/{*}row"):
        row_number = int(row.get("r", row_number + 1))
        column = 0
        for cell in row.findall("{*}c"):
            address = cell.get("r")
            if address:
                match = re.fullmatch(r"([A-Z]+)[1-9][0-9]*", address)
                if not match:
                    raise ValueError(f"Invalid cell address {address}")
                column = 0
                for letter in match[1]:
                    column = column * 26 + ord(letter) - 64
            else:
                column += 1
                n, address = column, str(row_number)
                while n:
                    n, digit = divmod(n - 1, 26)
                    address = chr(65 + digit) + address
            yield address, cell
