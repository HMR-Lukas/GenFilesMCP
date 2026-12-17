"""Keep Excel's original table metadata and copy only validated scalar results."""
from io import BytesIO
from time import monotonic
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils import coordinate_to_tuple

from utils.excel_columns import ExcelColumn
from utils.excel_read import ExcelError, _events, _links, _relationship_id, _root, _value
from utils.file_limits import check_office
from utils.office_export import recalculate_generated_excel


def _store_result(cell, value):
    """Write the cached scalar using the XLSX type of the result, preserving the formula."""
    kind = "b" if isinstance(value, bool) else "str" if isinstance(value, str) else "n"
    cell.set("t", kind)
    node = cell.find("{*}v")
    if node is None:
        node = etree.SubElement(cell, "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
    node.text = str(int(value)) if kind == "b" else str(value)


def _results(stream, names, formulas):
    # Read raw caches so an empty string remains distinct from a missing result,
    # and date serials survive without converting through a Python datetime.
    check_office(stream, "xlsx")
    results = {}
    deadline = monotonic() + 20
    with ZipFile(stream) as archive:
        book = _root(archive, "xl/workbook.xml")
        sheets = book.findall("{*}sheets/{*}sheet")
        if [entry.get("name") for entry in sheets] != names:
            raise ExcelError("Unexpected worksheets after recalculation.")
        links = _links(archive, "xl/workbook.xml")
        for name, sheet in zip(names, sheets):
            path = links[_relationship_id(sheet)]
            for cell in _events(archive, path, ("{*}c", "{*}row"), deadline):
                if etree.QName(cell).localname != "c":
                    continue
                address = cell.get("r")
                key = name, address
                if key not in formulas:
                    continue
                if cell.get("t") not in (None, "n", "str", "b", "e"):
                    raise ExcelError(f"Unsupported calculation result at {name}!{address}.")
                kind, value = _value(cell, ())
                if kind == "error":
                    hint = {"#N/A": "Check the lookup key or supply a fallback.",
                            "#DIV/0!": "Check the denominator or use IFERROR(expression,0).",
                            "#REF!": "Check the range and index bounds.",
                            "#VALUE!": "Check argument types and range sizes."}.get(value, "")
                    raise ExcelError(f"Calculation failed at {name}!{address}: {value} {hint}".strip())
                if value is not None:
                    results[key] = value
    stream.seek(0)
    if results.keys() != formulas.keys():
        name, address = next(iter(formulas.keys() - results.keys()))
        raise ExcelError(f"No calculated result at {name}!{address}.")
    return results


def with_calculated_values(source, specs, formulas, design, dashboard=None):
    names = [s.name for s in specs]
    try:
        calculated = recalculate_generated_excel(source)
        results = _results(calculated, names, formulas)
    except ExcelError:
        raise
    except Exception as exc:
        raise ExcelError("LibreOffice recalculation unavailable. No workbook was published.") from exc

    # These are fresh openpyxl packages, with numbered worksheet parts in creation order.
    parts = {f"xl/worksheets/sheet{i}.xml": spec for i, spec in enumerate(specs, 1)}
    numeric_sources = set()
    if dashboard:
        numeric_sources.update((dashboard.source_sheet, m.column) for m in dashboard.metrics)
        numeric_sources.update((dashboard.source_sheet, h) for chart in dashboard.charts for h in chart.series)
    general = ExcelColumn()
    output = BytesIO()
    with ZipFile(source) as original, ZipFile(output, "w") as updated:
        for entry in original.infolist():
            data = original.read(entry)
            spec = parts.get(entry.filename)
            if spec:
                name = spec.name
                root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
                widths = {int(c.get("min")): c for c in root.findall("{*}cols/{*}col")}
                for formula in root.iter("{*}f"):
                    cell = formula.getparent()
                    key = name, cell.get("r")
                    if formulas.get(key) != "=" + (formula.text or ""):
                        raise ExcelError(f"Unexpected formula at {name}!{key[1]}.")
                    _store_result(cell, results[key])
                    row, col = coordinate_to_tuple(key[1])
                    block = next(b for b in spec.blocks if b.first_col <= col <= b.max_column
                                 and b.header_row < row <= b.max_row)
                    header = block.headers[col-block.first_col]
                    setting = block.columns.get(header, general)
                    value = results[key]
                    if block is spec and (name, header) in numeric_sources and type(value) not in (int, float):
                        raise ExcelError(f"Dashboard requires a numeric result at {name}!{key[1]}.")
                    if ((setting.type == "text" and not isinstance(value, str)) or
                            (setting.type not in ("general", "text") and type(value) not in (int, float))):
                        raise ExcelError(f"Result at {name}!{key[1]} does not fit {setting.type}. Use a general column.")
                    if not setting.width:
                        if setting.total == "count" and row > block.header_row + len(block.rows):
                            display = f"{value:,}"
                        elif setting.type == "integer":
                            display = f"{value:,.0f}"
                        else:
                            display = setting.display(value)
                        needed = min(design.max_width, len(display)*design.font_size/11 + 5)
                        if needed > float(widths[col].get("width")):
                            widths[col].set("width", str(needed))
                data = etree.tostring(root, encoding="utf-8")
            updated.writestr(entry, data)
    output.seek(0)
    saved = _results(output, names, formulas)
    if saved != results or any(isinstance(v, bool) != isinstance(saved[k], bool) for k, v in results.items()):
        raise ExcelError("Saved formula results differ from the calculated values.")
    return output
