"""Bounded XLSX inspection. Read package data only, never evaluate a formula."""
from hashlib import sha256
from datetime import datetime
import json
from math import isclose, isfinite
import posixpath
import re
from time import monotonic
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format
from openpyxl.utils import get_column_letter, range_boundaries

from utils.file_limits import check_office

MAX_CELLS = 250_000
MAX_RANGE = 1000
PAGE_BYTES = 192 * 1024
MAX_OBJECTS = 100


class ExcelError(ValueError):
    """Message suitable for a tool response."""


def _bounds(address):
    if not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}(:[A-Za-z]{1,3}[1-9][0-9]{0,6})?", address):
        raise ExcelError("Use a single A1 cell or rectangle, for example B2:D20.")
    x, y, right, bottom = range_boundaries(address.upper())
    if not (x <= right <= 16384 and y <= bottom <= 1048576):
        raise ExcelError("Invalid Excel range.")
    return x, y, right, bottom


def _root(archive, path):
    if archive.getinfo(path).file_size > 4 * 1024**2:
        raise ExcelError("Workbook metadata exceeds 4 MiB per part.")
    return etree.fromstring(archive.read(path), etree.XMLParser(resolve_entities=False, no_network=True))


def _relationship_id(node):
    return next(key for attr, key in node.attrib.items() if attr.endswith("}id"))


def _links(archive, part):
    directory, name = posixpath.split(part)
    path = posixpath.join(directory, "_rels", name + ".rels")
    if path not in archive.namelist():
        return {}
    return {link.get("Id"): posixpath.normpath(posixpath.join(directory, link.get("Target"))).lstrip("/")
            for link in _root(archive, path).findall("{*}Relationship")
            if link.get("TargetMode") != "External"}


def _events(archive, path, tags, deadline):
    with archive.open(path) as stream:
        for _, node in etree.iterparse(stream, tag=tags, resolve_entities=False, no_network=True):
            if monotonic() > deadline:
                raise ExcelError("Workbook scan exceeded 20 seconds.")
            yield node
            node.clear()
            parent = node.getparent()
            while node.getprevious() is not None:
                del parent[0]


def _text(node):
    if node is None:
        return None
    return "".join(t.text or "" for t in node.xpath('./*[local-name()="t"] | '
                   './*[local-name()="r"]/*[local-name()="t"]'))


def _formats(archive):
    if "xl/styles.xml" not in archive.namelist():
        return ["General"]
    styles = _root(archive, "xl/styles.xml")
    codes = {**BUILTIN_FORMATS, **{int(n.get("numFmtId")): n.get("formatCode")
                                  for n in styles.findall("{*}numFmts/{*}numFmt")}}
    return [codes.get(int(x.get("numFmtId", 0))) for x in styles.findall("{*}cellXfs/{*}xf")] or ["General"]


def _value(cell, strings):
    kind = cell.get("t", "n")
    raw = cell.findtext("{*}v")
    if kind == "inlineStr":
        return "text", _text(cell.find("{*}is"))
    if kind == "str" and raw == "":
        return "text", ""
    if raw is None or raw == "":
        return "blank", None
    if kind == "s":
        return "text", strings[int(raw)]
    if kind == "b":
        if raw not in ("0", "1", "false", "true"):
            raise ExcelError("Invalid boolean cell.")
        return "boolean", raw in ("1", "true")
    if kind == "n":
        number = float(raw)
        if not isfinite(number):
            raise ExcelError("Non-finite worksheet number.")
        return "number", int(raw) if re.fullmatch(r"-?\d+", raw) else number
    return {"str": "text", "e": "error", "d": "date"}[kind], raw


def _record(cell, strings, formats):
    kind, value = _value(cell, strings)
    style = int(cell.get("s", 0))
    if not 0 <= style < len(formats):
        raise ExcelError("Invalid cell style reference.")
    code = formats[style]
    result = {"type": kind, "value": value, "number_format": code}
    if kind == "number" and is_date_format(code):
        result["type"] = "date_serial"
    formula = cell.find("{*}f")
    if formula is not None:
        result.update(type="formula", value=None, formula="=" + formula.text if formula.text else None,
                      formula_kind=formula.get("t", "normal"), cached_value=value,
                      cached_type="date_serial" if kind == "number" and is_date_format(code) else kind,
                      cache_status="missing" if value is None else "possibly_stale")
    return result


def _chart_info(archive, drawing):
    links = _links(archive, drawing)
    for chart in _root(archive, drawing).iter("{*}chart"):
        path = links.get(_relationship_id(chart))
        if not path or not path.startswith("xl/charts/"):
            continue
        root = _root(archive, path)
        plot = root.find(".//{*}plotArea")
        if plot is None:
            continue
        title = "".join(t.text or "" for t in root.findall(".//{*}chart/{*}title//{*}t"))
        for item in plot:
            if not isinstance(item.tag, str) or not item.tag.endswith("Chart"):
                continue
            kind = etree.QName(item).localname.removesuffix("Chart")
            direction = item.find("{*}barDir")
            if kind == "bar" and direction is not None and direction.get("val") == "col":
                kind = "column"
            series = item.findall("{*}ser")
            yield dict(type=kind, title=title[:120], series=[
                {"categories": s.findtext("{*}cat/{*}*/{*}f"), "values": s.findtext("{*}val/{*}*/{*}f")}
                for s in series[:8]], truncated=len(series) > 8 or len(title) > 120)


def _scan(archive, part, bounds, budget, deadline, *, include_tables=False):
    first_x, first_y, last_x, last_y = 16385, 1048577, 0, 0
    tables, merges, selected, details = [], [], {}, []
    charts = []
    truncated = False
    links = _links(archive, part)
    row = col = 0
    # Streaming over explicit cells avoids expanding sparse worksheet dimensions.
    with archive.open(part) as stream:
        for event, node in etree.iterparse(stream, events=("start", "end"),
                tag=("{*}row", "{*}c", "{*}mergeCell", "{*}tablePart", "{*}drawing"),
                resolve_entities=False, no_network=True):
            if monotonic() > deadline:
                raise ExcelError("Workbook scan exceeded 20 seconds.")
            tag = etree.QName(node).localname
            if event == "start":
                if tag == "row":
                    row, col = int(node.get("r", row + 1)), 0
                continue
            if tag == "c":
                budget -= 1
                if budget < 0:
                    raise ExcelError("Worksheet scan exceeds 250000 explicit cells.")
                address = node.get("r") or f"{get_column_letter(col+1)}{row}"
                if ":" in address:
                    raise ExcelError("Invalid cell coordinate.")
                x, y, _, _ = _bounds(address)
                col = x
                first_x, first_y = min(first_x, x), min(first_y, y)
                last_x, last_y = max(last_x, x), max(last_y, y)
                if bounds and bounds[0] <= x <= bounds[2] and bounds[1] <= y <= bounds[3]:
                    if (x, y) in selected:
                        raise ExcelError("Duplicate cell address.")
                    selected[x, y] = node
                    node.getparent().remove(node)
                    continue
            elif tag == "drawing" and not bounds:
                drawing = links.get(_relationship_id(node))
                if drawing and drawing.startswith("xl/drawings/"):
                    for chart in _chart_info(archive, drawing):
                        if len(charts) >= 12:
                            truncated = True
                            break
                        charts.append(chart)
            elif tag == "mergeCell" and not bounds:
                if len(merges) < MAX_OBJECTS:
                    merges.append(node.get("ref"))
                else:
                    truncated = True
            elif tag == "tablePart" and (include_tables or not bounds):
                if len(tables) < MAX_OBJECTS:
                    table = _root(archive, links[_relationship_id(node)])
                    tables.append({"name": table.get("displayName"), "range": table.get("ref")})
                    fields = table.findall("{*}tableColumns/{*}tableColumn")
                    details.append({"name": table.get("displayName"),
                                    "totals_rows": int(table.get("totalsRowCount", 0)),
                                    "calculated_columns": [f.get("name") for f in fields
                                                           if f.find("{*}calculatedColumnFormula") is not None]})
                else:
                    truncated = True
            node.clear()
            while node.getprevious() is not None:
                del node.getparent()[0]
    used = f"{get_column_letter(first_x)}{first_y}:{get_column_letter(last_x)}{last_y}" if last_x else None
    return dict(used_range=used, tables=tables, table_details=details, charts=charts,
                merged_ranges=merges, truncated=truncated), selected, budget


def _selected_strings(archive, selected, deadline):
    needed = {int(c.findtext("{*}v")) for c in selected.values() if c.get("t") == "s"}
    strings = {}
    if needed:
        for i, item in enumerate(_events(archive, "xl/sharedStrings.xml", "{*}si", deadline)):
            if i in needed:
                strings[i] = _text(item)
                if len(strings) == len(needed):
                    break
    return strings


def _page(archive, selected, bounds, offset, deadline):
    x, y, right, bottom = bounds
    width = right - x + 1
    count = width * (bottom - y + 1)
    if not 0 <= offset < count:
        raise ExcelError("Offset outside requested range.")
    strings = _selected_strings(archive, selected, deadline)
    formats = _formats(archive)
    cells, size = [], 0
    for index in range(offset, count):
        col, row = x + index % width, y + index // width
        cell = selected.get((col, row))
        record = _record(cell, strings, formats) if cell is not None else dict(type="blank", value=None, number_format=None)
        record["address"] = f"{get_column_letter(col)}{row}"
        size += len(json.dumps(record, ensure_ascii=False).encode()) + 2
        if size > PAGE_BYTES:
            if not cells:
                raise ExcelError("Cell exceeds response size limit.")
            break
        cells.append(record)
    end = offset + len(cells)
    return dict(cells=cells, truncated=end < count, next_offset=end if end < count else None)


def inspect_excel(source, sheet=None, area=None, offset=0):
    if (sheet is None) != (area is None) or (area is None and offset):
        raise ExcelError("Supply both sheet and range for a cell query.")
    bounds = _bounds(area) if area is not None else None
    if bounds and (bounds[2]-bounds[0]+1)*(bounds[3]-bounds[1]+1) > MAX_RANGE:
        raise ExcelError("Request a smaller range of at most 1000 cells.")
    check_office(source, "xlsx")
    deadline = monotonic() + 20
    with ZipFile(source) as archive:
        book = _root(archive, "xl/workbook.xml")
        links = _links(archive, "xl/workbook.xml")
        sheets = book.findall("{*}sheets/{*}sheet")
        if not 1 <= len(sheets) <= 128:
            raise ExcelError("Expected 1 to 128 worksheets.")
        props = book.find("{*}workbookPr")
        result = dict(source_version=sha256(source.getbuffer()).hexdigest(),
                      date_system="1904" if props is not None and props.get("date1904") in ("1", "true") else "1900",
                      warnings=[])
        budget = MAX_CELLS
        summary = []
        for entry in sheets:
            name = entry.get("name")
            if sheet is not None and name != sheet:
                continue
            part = links[_relationship_id(entry)]
            info, cells, budget = _scan(archive, part, bounds, budget, deadline)
            if bounds:
                page = _page(archive, cells, bounds, offset, deadline)
                if any(c["type"] == "formula" for c in page["cells"]):
                    result["warnings"].append("Formulas are not calculated. Stored results may be stale or missing.")
                return dict(result, sheet=name, range=area, **page)
            summary.append(dict(name=name, visibility=entry.get("state", "visible"), **info))
        if sheet is not None:
            raise ExcelError("Unknown worksheet. Inspect the workbook first.")
        if any(s["truncated"] for s in summary):
            result["warnings"].append("Overview limited to 100 tables, 100 merges and 12 charts per sheet.")
        if len(json.dumps(summary).encode()) > PAGE_BYTES:
            raise ExcelError("Workbook overview exceeds response size limit.")
        return dict(result, sheets=summary)


def verify_excel(source, specs, formulas=None):
    """Compare every generated cell with the input before publishing either format."""
    check_office(source, "xlsx")
    formulas = formulas or {}
    if any(s.table_name or s.tables or s.sections for s in specs):
        overview = inspect_excel(source)["sheets"]
        for spec, info in zip(specs, overview, strict=True):
            expected = [{"name": b.table_name, "range": b.table_ref} for b in spec.blocks if b.table_name]
            merges = {s.range.upper() for s in spec.sections if s.bounds[:2] != s.bounds[2:]}
            if not merges.issubset(info["merged_ranges"]):
                raise ExcelError(f"Missing merged section in {spec.name}.")
            if info["tables"] != expected:
                raise ExcelError(f"Unexpected Excel table in {spec.name}.")
    book = load_workbook(source, read_only=True, keep_links=False)
    try:
        if book.sheetnames != [spec.name for spec in specs]:
            raise ExcelError("Worksheet names changed during export.")
        for spec in specs:
            ws = book[spec.name]
            if (ws.max_row, ws.max_column) != spec.dimensions:
                raise ExcelError(f"Unexpected dimensions in {spec.name}.")
            rows = list(ws.rows)
            labels = [(b.top, b.first_col, b.title) for b in spec.blocks if b.title]
            labels.extend((s.bounds[1], s.bounds[0], s.text) for s in spec.sections)
            for row, col, text in labels:
                cell = rows[row-1][col-1]
                if cell.data_type != "s" or cell.value != text:
                    raise ExcelError(f"Export mismatch at {spec.name}!{get_column_letter(col)}{row}.")
            for block in spec.blocks:
                requested = [block.headers, *block.rows]
                if block.has_totals:
                    requested.append(block.total_row)
                for row, expected in enumerate(requested, block.header_row):
                    actual = rows[row-1][block.first_col-1:block.max_column]
                    is_total = row > block.header_row + len(block.rows)
                    for col, (value, cell) in enumerate(zip(expected, actual, strict=True), block.first_col):
                        address = f"{get_column_letter(col)}{row}"
                        formula = formulas.get((spec.name, address))
                        setting = block.columns.get(block.headers[col-block.first_col]) if row > block.header_row else None
                        if setting and setting.type != "general" and (not is_total or formula):
                            code = "#,##0" if is_total and setting.total == "count" else setting.format_code
                            if cell.number_format != code:
                                raise ExcelError(f"Format mismatch at {spec.name}!{address}.")
                        if formula:
                            if cell.data_type != "f" or cell.value != formula:
                                raise ExcelError(f"Formula mismatch at {spec.name}!{address}.")
                            continue
                        kind = "s" if isinstance(value, str) else "b" if isinstance(value, bool) else "n"
                        same = cell.value == value
                        if not is_total and setting and setting.type == "date" and value is not None:
                            kind = "d"
                            same = cell.value == datetime.fromisoformat(value)
                        if type(value) is float and type(cell.value) in (float, int):
                            same = isclose(cell.value, value, rel_tol=1e-15)
                        if cell.data_type != kind or not same:
                            raise ExcelError(f"Export mismatch at {spec.name}!{get_column_letter(col)}{row}.")
    finally:
        book.close()
        source.seek(0)
