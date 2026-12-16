"""Read-only aggregation over an explicit worksheet rectangle."""
from datetime import date
from math import fsum, isfinite
import re
from time import monotonic
from zipfile import ZipFile

from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from utils.excel_edit import version
from utils.excel_read import (MAX_CELLS, ExcelError, _bounds, _formats, _links, _record,
                              _relationship_id, _root, _scan, _selected_strings)
from utils.file_limits import check_office


def _read_range(source, query, bounds):
    left, header, right, bottom = bounds
    if bottom <= header or (right-left+1)*(bottom-header+1) > 100_000:
        raise ExcelError("Select headers and at least one data row within 100000 cells.")
    if query.by_month and not query.group_by:
        raise ExcelError("Select a date column as group_by for monthly analysis.")
    check_office(source, "xlsx")
    deadline = monotonic() + 20
    with ZipFile(source) as archive:
        book = _root(archive, "xl/workbook.xml")
        entries = [e for e in book.findall("{*}sheets/{*}sheet") if e.get("name") == query.sheet]
        if len(entries) != 1:
            raise ExcelError("Choose a single existing worksheet.")
        props = book.find("{*}workbookPr")
        mac = props is not None and props.get("date1904") in ("1", "true")
        path = _links(archive, "xl/workbook.xml")[_relationship_id(entries[0])]
        if not path.startswith("xl/worksheets/"):
            raise ExcelError("Unsupported worksheet relationship.")
        info, cells, _ = _scan(archive, path, bounds, MAX_CELLS, deadline, include_tables=True)
        if info["truncated"]:
            raise ExcelError("Analysis supports at most 100 tables per worksheet.")
        if not info["used_range"]:
            raise ExcelError("Empty worksheet.")
        _, _, max_col, max_row = _bounds(info["used_range"])
        if right > max_col or bottom > max_row:
            raise ExcelError("Choose a range inside the inspected worksheet.")
        for table, detail in zip(info["tables"], info["table_details"]):
            a, _, c, d = _bounds(table["range"])
            if detail["totals_rows"] and header < d <= bottom and left <= c and right >= a:
                raise ExcelError("Exclude the native totals row from the analysis range.")
        strings = _selected_strings(archive, cells, deadline)
        formats = _formats(archive)
    for (col, row), node in cells.items():
        formula = node.findtext("{*}f") or ""
        if row <= header or not re.match(r"\s*SUBTOTAL\s*\(", formula, re.I):
            continue
        letter = get_column_letter(col)
        ref = re.fullmatch(r"SUBTOTAL\(\d+,([A-Z]+)(\d+):([A-Z]+)(\d+)\)",
                           re.sub(r"[\s$]", "", formula).upper())
        # A horizontal per-row calculation does not aggregate preceding detail rows.
        if ref and int(ref[2]) == int(ref[4]) == row:
            continue
        if (ref and row == bottom and ref[1] == ref[3] == letter
                and header < int(ref[2]) <= int(ref[4]) < row):
            area = f"{get_column_letter(left)}{header}:{get_column_letter(right)}{bottom-1}"
            raise ExcelError(f"Exclude the SUBTOTAL row at {query.sheet}!{letter}{row}. Use {area}.")
        raise ExcelError(f"Review SUBTOTAL at {query.sheet}!{letter}{row} and select detail rows only.")
    return cells, strings, formats, mac


def analyze_excel(source, query):
    bounds = _bounds(query.range)
    left, header, right, bottom = bounds
    cells, strings, formats, mac = _read_range(source, query, bounds)
    cached = 0

    def read(col, row):
        nonlocal cached
        address = f"{get_column_letter(col)}{row}"
        node = cells.get((col, row))
        if node is None:
            return None
        cell = _record(node, strings, formats)
        kind, value = cell["type"], cell["value"]
        if kind == "formula":
            cached += 1
            kind, value = cell["cached_type"], cell["cached_value"]
            if value is None:
                raise ExcelError(f"Missing formula result at {query.sheet}!{address}.")
        if kind == "error":
            raise ExcelError(f"Excel error at {query.sheet}!{address}.")
        if kind == "date_serial":
            stamp = from_excel(value, MAC_EPOCH if mac else WINDOWS_EPOCH)
            return stamp.isoformat()[:10]
        return value

    columns = {}
    for col in range(left, right+1):
        name = read(col, header)
        if not isinstance(name, str) or not name.strip() or name in columns:
            raise ExcelError("Use a single row of unique text headings.")
        columns[name] = col
    keys = {query.column, *query.filters}
    if query.group_by is not None:
        keys.add(query.group_by)
    if not keys <= columns.keys():
        raise ExcelError("Column names must match the selected headings exactly.")

    def matches(value, expected):
        return isinstance(value, bool) == isinstance(expected, bool) and value == expected

    groups = {}
    matched = 0
    for row in range(header+1, bottom+1):
        values = {}

        def get(name):
            if name not in values:
                values[name] = read(columns[name], row)
            return values[name]

        if not all(matches(get(key), val) for key, val in query.filters.items()):
            continue
        matched += 1
        label = get(query.group_by) if query.group_by else None
        if query.by_month and label not in (None, ""):
            try:
                label = date.fromisoformat(label).isoformat()[:7]
            except (TypeError, ValueError):
                raise ExcelError(f"Expected an Excel date or ISO date in row {row}.") from None
        if isinstance(label, str) and len(label) > 150:
            raise ExcelError("Group labels must be at most 150 characters.")
        group = groups.setdefault((isinstance(label, bool), label),
                                  {"group": label, "rows": 0, "missing": 0, "non_numeric": 0, "numbers": []})
        if len(groups) > 100:
            raise ExcelError("More than 100 groups. Narrow the range or apply filters.")
        group["rows"] += 1
        value = get(query.column)
        if type(value) in (int, float):
            group["numbers"].append(value)
        elif value in (None, ""):
            group["missing"] += 1
        else:
            group["non_numeric"] += 1
    results = list(groups.values())
    if query.by_month:
        results.sort(key=lambda g: g["group"] or "")
    for group in results:
        numbers = group.pop("numbers")
        total = fsum(numbers)
        if not isfinite(total):
            raise ExcelError("Numeric range exceeds the supported precision.")
        group.update(count=len(numbers), sum=total if numbers else None,
                     average=total/len(numbers) if numbers else None, min=min(numbers, default=None),
                     max=max(numbers, default=None))
    return dict(source_version=version(source), **query.model_dump(exclude={"file_id"}),
                rows_scanned=bottom-header, rows_matched=matched, groups=results, cached_cells=cached,
                warnings=["Stored formula results may be stale. No recalculation was performed."] if cached else [])
