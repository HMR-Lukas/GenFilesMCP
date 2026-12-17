"""Edit a copy and verify changed worksheets and table definitions."""
from datetime import date
from hashlib import sha256
from io import BytesIO
import json
import re
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel
from openpyxl.utils import get_column_letter, coordinate_to_tuple

from utils.excel_calculation import _results, _store_result
from utils.excel_columns import FormulaCell
from utils.excel_formulas import Expression, check_cycles
from utils.excel_read import (ExcelError, _bounds, _formats, _links, _record, _relationship_id,
                              _root, _text, _value)
from utils.file_limits import check_office
from utils.office_export import recalculate_generated_excel
from utils.pydantic_models_endpoints import INVALID_XML

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
MAX_AREA = 100_000


def version(source):
    return sha256(source.getbuffer()).hexdigest()


class Worksheet:
    header_row = 0

    def __init__(self, archive, entry, path):
        self.name = entry.get("name")
        self.visibility = entry.get("state", "visible")
        self.path = path
        self.root = _root(archive, path)
        if self.root.tag != NS + "worksheet":
            raise ExcelError("Only standard XLSX worksheets are supported.")
        self.locked = self.root.find(NS + "sheetProtection") is not None
        self.rows = {}
        self.cells = {}
        self.max_row = self.max_column = 0
        self.dirty = False
        for row in self.root.findall("{*}sheetData/{*}row"):
            number = int(row.get("r"))
            if number in self.rows:
                raise ExcelError("Duplicate worksheet row.")
            self.rows[number] = row
            for cell in row.findall(NS + "c"):
                address = cell.get("r")
                y, x = coordinate_to_tuple(address)
                if y != number or address != f"{get_column_letter(x)}{y}" or address in self.cells:
                    raise ExcelError("Invalid or duplicate cell address.")
                self.cells[address] = cell
                self.max_row = max(self.max_row, y)
                self.max_column = max(self.max_column, x)
        self.merges = [_bounds(m.get("ref")) for m in self.root.findall("{*}mergeCells/{*}mergeCell")]
        self.tables = []
        self.table_parts = {}
        links = _links(archive, path)
        for part in self.root.findall("{*}tableParts/{*}tablePart"):
            table_path = links[_relationship_id(part)]
            table = _root(archive, table_path)
            self.table_parts[table_path] = table
            self.tables.append((_bounds(table.get("ref")), int(table.get("totalsRowCount", 0)),
                                table.findall("{*}tableColumns/{*}tableColumn")))

    def dropdowns(self):
        for rule in self.root.iter("{*}dataValidation"):
            if rule.get("type") != "list":
                continue
            # Extended Excel validations store sqref in a child instead of an attribute.
            refs = rule.get("sqref") or rule.findtext("{*}sqref")
            if not refs:
                raise ExcelError(f"Missing dropdown range on {self.name}.")
            for ref in refs.split():
                yield _bounds(ref.replace("$", "")), rule

    def target(self, x, y, writing):
        address = f"{get_column_letter(x)}{y}"
        if self.locked or x > self.max_column or y > self.max_row or y not in self.rows:
            raise ExcelError(f"{self.name}!{address} is protected or outside existing rows.")
        for a, b, c, d in self.merges:
            if a <= x <= c and b <= y <= d and (x, y) != (a, b):
                raise ExcelError(f"{self.name}!{address} is a merged continuation.")
        for (a, b, c, d), totals, fields in self.tables:
            if a <= x <= c and b <= y <= d:
                calculated = fields[x-a].find("{*}calculatedColumnFormula") is not None
                if writing and (y == b or y > d-totals or calculated):
                    raise ExcelError(f"{self.name}!{address} belongs to a table header, total or calculated column.")
        cell = self.cells.get(address)
        if cell is None:
            row = self.rows[y]
            cell = etree.Element(NS + "c", r=address)
            for i, current in enumerate(row):
                if current.tag != NS+"c" or coordinate_to_tuple(current.get("r"))[1] > x:
                    row.insert(i, cell)
                    break
            else:
                row.append(cell)
            self.cells[address] = cell
        if writing and any(child.tag not in (NS+"is", NS+"v", NS+"f") for child in cell):
            raise ExcelError(f"Unsupported cell content at {self.name}!{address}.")
        self.dirty = True
        return cell


class Package:
    def __init__(self, source):
        check_office(source, "xlsx")
        self.source = source
        self.sheets = {}
        self.updated_tables = {}
        self.updated_charts = {}
        with ZipFile(source) as archive:
            book = _root(archive, "xl/workbook.xml")
            props = book.find("{*}workbookPr")
            self.date1904 = props is not None and props.get("date1904") in ("1", "true")
            self.defined_names = [(n.get("name"), n.get("localSheetId"))
                                  for n in book.findall("{*}definedNames/{*}definedName")]
            protection = book.find("{*}workbookProtection")
            self.locked = protection is not None and bool(protection.attrib)
            self.parts = {n: sha256(archive.read(n)).digest() for n in archive.namelist()}
            self.strings = []
            if "xl/sharedStrings.xml" in self.parts:
                self.strings = [_text(n) for n in _root(archive, "xl/sharedStrings.xml").findall("{*}si")]
            self.formats = _formats(archive)
            links = _links(archive, "xl/workbook.xml")
            area = 0
            paths = set()
            for entry in book.findall("{*}sheets/{*}sheet"):
                path = links[_relationship_id(entry)]
                if path in paths or not path.startswith("xl/worksheets/"):
                    raise ExcelError("Unsupported worksheet relationship.")
                paths.add(path)
                sheet = Worksheet(archive, entry, path)
                area += sheet.max_row * sheet.max_column
                if area > MAX_AREA or len(paths) > 32 or sheet.name in self.sheets:
                    raise ExcelError("Edit and comparison support up to 32 sheets and 100000 rectangular cells.")
                self.sheets[sheet.name] = sheet
            if not self.sheets:
                raise ExcelError("Missing worksheets.")

    def record(self, cell):
        if cell is None:
            return None
        return dict(_record(cell, self.strings, self.formats), style=int(cell.get("s", 0)))

    def apply(self, changes):
        if self.locked or any(n.lower().startswith(("_xmlsignatures/", "xl/externallinks/", "xl/pivot",
                "xl/connections", "xl/calcchain", "xl/querytables/", "xl/embeddings/")) for n in self.parts):
            raise ExcelError("Protected, signed or linked workbooks and advanced calculation parts are read-only.")
        targets = set()
        styles = {(s.name, addr): cell.get("s", "0") for s in self.sheets.values() for addr, cell in s.cells.items()}
        dropdowns = {}
        for change in changes:
            sheet = self.sheets.get(change.sheet)
            if sheet is None:
                raise ExcelError("Unknown worksheet.")
            x, y, right, bottom = _bounds(change.range)
            if len(targets)+(right-x+1)*(bottom-y+1) > 1000:
                raise ExcelError("Edit at most 1000 cells per copy.")
            values = change.values
            if values is not None and (len(values) != bottom-y+1 or any(len(r) != right-x+1 for r in values)):
                raise ExcelError("Values must exactly match the rectangular range.")
            style = None
            if change.copy_style_from:
                style = styles.get((sheet.name, change.copy_style_from.upper()))
                if style is None:
                    raise ExcelError("Choose an existing single cell as the style source.")
            if values is not None and sheet.name not in dropdowns:
                dropdowns[sheet.name] = list(sheet.dropdowns())
            for r in range(y, bottom+1):
                for c in range(x, right+1):
                    cell = sheet.target(c, r, values is not None)
                    key = sheet.name, cell.get("r")
                    if key in targets:
                        raise ExcelError("Overlapping edits are not allowed.")
                    targets.add(key)
                    if style is not None:
                        cell.set("s", style)
                    if values is not None:
                        value = values[r-y][c-x]
                        for (left, top, end, stop), rule in dropdowns[sheet.name]:
                            if left <= c <= end and top <= r <= stop:
                                _check_dropdown(rule, value, f"{sheet.name}!{key[1]}")
                        _write(cell, _typed_value(self, cell, value))
        return targets

    def save(self):
        output = BytesIO()
        changed = {s.path: s.root for s in self.sheets.values() if s.dirty}
        changed.update(self.updated_tables)
        changed.update(self.updated_charts)
        with ZipFile(self.source) as original, ZipFile(output, "w") as out:
            for part in original.infolist():
                root = changed.get(part.filename)
                data = etree.tostring(root, encoding="utf-8") if root is not None else original.read(part)
                out.writestr(part, data)
        output.seek(0)
        return output


def _check_dropdown(rule, value, address):
    source = rule.findtext(NS+"formula1") or ""
    if rule.get("type") != "list" or not re.fullmatch(r'"[^"]+"', source):
        raise ExcelError(f"Only literal dropdown lists are supported at {address}.")
    if value is None and rule.get("allowBlank") in ("1", "true"):
        return
    if value not in source[1:-1].split(","):
        raise ExcelError(f"Value outside dropdown list at {address}.")


def _typed_value(package, cell, value):
    if value is None or isinstance(value, FormulaCell):
        return value
    code = package.formats[int(cell.get("s", 0))]
    if is_date_format(code):
        try:
            parsed = date.fromisoformat(value)
            if parsed.isoformat() != value or parsed.year < (1904 if package.date1904 else 1900):
                raise ValueError
        except (ValueError, TypeError):
            raise ExcelError(f"Expected YYYY-MM-DD at {cell.get('r')}.") from None
        return to_excel(parsed, MAC_EPOCH if package.date1904 else WINDOWS_EPOCH)
    if code == "@" and not isinstance(value, str):
        raise ExcelError(f"Expected text at {cell.get('r')}.")
    if code and code.startswith(("#,##0", "0%", "0.")) and type(value) not in (int, float):
        raise ExcelError(f"Expected a numeric value at {cell.get('r')}.")
    return value


def _write(cell, value):
    for child in list(cell):
        cell.remove(child)
    cell.set("t", "n")
    if isinstance(value, FormulaCell):
        text = value.formula.strip().removeprefix("=").strip()
        if not text or text.startswith("="):
            raise ExcelError("Expected one Excel expression.")
        etree.SubElement(cell, NS+"f").text = text
    elif isinstance(value, str):
        if INVALID_XML.search(value):
            raise ExcelError("Invalid XML character in replacement.")
        cell.set("t", "inlineStr")
        text = etree.SubElement(etree.SubElement(cell, NS+"is"), NS+"t")
        text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = value
    elif isinstance(value, bool):
        cell.set("t", "b")
        etree.SubElement(cell, NS+"v").text = str(int(value))
    elif value is not None:
        if type(value) is int and abs(value) >= 10**15:
            raise ExcelError("Use literal text for long integers.")
        etree.SubElement(cell, NS+"v").text = str(value)


def recalculate(package, targets):
    """Build a clean calculation workbook containing only validated expressions and literal cells."""
    formulas, graph = {}, {}
    budget = [500_000]
    for name, sheet in package.sheets.items():
        for addr, cell in sheet.cells.items():
            f = cell.find(NS+"f")
            if f is None:
                continue
            if f.attrib or not f.text or len(f.text) > 400 or len(formulas) >= 25000:
                raise ExcelError(f"Unsupported formula at {name}!{addr}.")
            try:
                expr = Expression(f.text, package.sheets, sheet, coordinate_to_tuple(addr)[0], budget)
                formulas[name, addr] = expr.compile()
                graph[name, addr] = expr.dependencies
                if (name, addr) in targets:
                    f.text = formulas[name, addr][1:]
            except ExcelError as exc:
                raise ExcelError(f"{name}!{addr}: {exc}") from exc
    if not formulas:
        return
    check_cycles(graph)
    mirror = Workbook()
    mirror.epoch = MAC_EPOCH if package.date1904 else WINDOWS_EPOCH
    mirror.remove(mirror.active)
    for name, sheet in package.sheets.items():
        ws = mirror.create_sheet(name)
        for index, row in sheet.rows.items():
            if row.get("hidden") in ("1", "true"):
                ws.row_dimensions[index].hidden = True
        for addr, cell in sheet.cells.items():
            if (name, addr) in formulas:
                ws[addr] = formulas[name, addr]
            else:
                kind, value = _value(cell, package.strings)
                if kind in ("error", "date"):
                    raise ExcelError(f"Unsupported calculation input at {name}!{addr}.")
                ws[addr] = value
                if isinstance(value, str):
                    ws[addr].data_type = "s"
    stream = BytesIO()
    mirror.save(stream)
    stream.seek(0)
    try:
        results = _results(recalculate_generated_excel(stream), list(package.sheets), formulas)
    except RuntimeError as exc:
        raise ExcelError("Cannot recalculate this copy. No file was uploaded.") from exc
    for (name, addr), value in results.items():
        sheet = package.sheets[name]
        cell = sheet.cells[addr]
        kind = "boolean" if isinstance(value, bool) else "text" if isinstance(value, str) else "number"
        if _value(cell, package.strings) != (kind, value):
            sheet.dirty = True
            _store_result(cell, value)


def _differences(left, right):
    for name in sorted(left.sheets.keys() | right.sheets.keys()):
        before = left.sheets[name].cells if name in left.sheets else {}
        after = right.sheets[name].cells if name in right.sheets else {}
        for addr in sorted(before.keys() | after.keys(), key=coordinate_to_tuple):
            old = left.record(before.get(addr))
            new = right.record(after.get(addr))
            if old != new:
                yield (name, addr), old, new


def compare_packages(left, right, targets=None):
    parts = sorted(n for n in left.parts.keys() | right.parts.keys() if left.parts.get(n) != right.parts.get(n))
    changes = []
    count = 0
    size = 0
    for key, old, new in _differences(left, right):
        if targets is not None and key not in targets:
            if not old or not new or not old.get("formula") or old["formula"] != new.get("formula"):
                raise ExcelError("An unrequested cell changed.")
        count += 1
        if len(changes) >= 100:
            continue
        change = dict(sheet=key[0], address=key[1], before=old, after=new)
        if targets is not None:
            change["reason"] = "requested" if key in targets else "recalculated"
        size += len(json.dumps(change, ensure_ascii=False).encode())
        if size <= 128*1024:
            changes.append(change)
    return dict(source_version=version(left.source), result_version=version(right.source),
                changes=changes, change_count=count, truncated=count > len(changes) or len(parts) > 100,
                changed_parts=parts[:100], changed_parts_count=len(parts))


def edit_copy(source, changes, append_rows=None):
    package = Package(source)
    for sheet in package.sheets.values():
        for cell in sheet.cells.values():
            formula = cell.find(NS+"f")
            if formula is not None and formula.attrib:
                raise ExcelError("Shared and array formulas are read-only.")
    targets = package.apply(changes)
    expansion = None
    if append_rows:
        from utils.excel_table import expand_table
        expansion = expand_table(package, append_rows, targets)
    recalculate(package, targets)
    output = package.save()
    saved = Package(output)
    if next(_differences(package, saved), None) is not None:
        raise ExcelError("Saved cells differ from the planned changes.")
    changed = {s.path for s in package.sheets.values() if s.dirty}
    for path, chart in package.updated_charts.items():
        if saved.parts.get(path) != sha256(etree.tostring(chart, encoding="utf-8")).digest():
            raise ExcelError("Unexpected change to the expanded chart.")
        changed.add(path)
    for path, table in package.updated_tables.items():
        actual = saved.sheets[append_rows.sheet].table_parts.get(path)
        if actual is None or etree.tostring(actual) != etree.tostring(table):
            raise ExcelError("Unexpected change to the expanded table.")
        changed.add(path)
    for name, digest in package.parts.items():
        if name not in changed and saved.parts.get(name) != digest:
            raise ExcelError("Unexpected change to a workbook part.")
    del package
    report = compare_packages(Package(source), saved, targets)
    if expansion:
        report["table_expansion"] = expansion
    if not report["change_count"]:
        raise ExcelError("The changes have no effect.")
    return output, report
