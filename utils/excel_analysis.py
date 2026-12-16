"""Read-only aggregation over an explicit worksheet rectangle."""
from datetime import date
from math import fsum, isfinite

from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from utils.excel_edit import Package, version
from utils.excel_read import ExcelError, _bounds


def analyze_excel(source, query):
    left, header, right, bottom = _bounds(query.range)
    if bottom <= header or (right-left+1)*(bottom-header+1) > 100_000:
        raise ExcelError("Select headers and at least one data row within 100000 cells.")
    package = Package(source)
    sheet = package.sheets.get(query.sheet)
    if not sheet or right > sheet.max_column or bottom > sheet.max_row:
        raise ExcelError("Choose a range inside the inspected worksheet.")
    if query.by_month and not query.group_by:
        raise ExcelError("Select a date column as group_by for monthly analysis.")
    for (a, b, c, d), totals, _ in sheet.tables:
        if totals and header < d <= bottom and left <= c and right >= a:
            raise ExcelError("Exclude the native totals row from the analysis range.")
    cached = 0

    def read(col, row):
        nonlocal cached
        address = f"{get_column_letter(col)}{row}"
        cell = package.record(sheet.cells.get(address))
        if not cell:
            return None
        kind, value = cell["type"], cell["value"]
        if kind == "formula":
            cached += 1
            kind, value = cell["cached_type"], cell["cached_value"]
            if value is None:
                raise ExcelError(f"Missing formula result at {query.sheet}!{address}.")
        if kind == "error":
            raise ExcelError(f"Excel error at {query.sheet}!{address}.")
        if kind == "date_serial":
            stamp = from_excel(value, MAC_EPOCH if package.date1904 else WINDOWS_EPOCH)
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
