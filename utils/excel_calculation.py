"""Keep Excel's original table metadata and copy only calculated numeric results."""
from io import BytesIO
from math import isfinite
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple

from utils.excel_columns import ExcelColumn
from utils.excel_read import ExcelError
from utils.office_export import recalculate_generated_excel


def _results(stream, names, formulas):
    book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
    results = {}
    try:
        if book.sheetnames != names:
            raise ExcelError("Unexpected worksheets after recalculation.")
        for sheet in book:
            for row in sheet.rows:
                for cell in row:
                    if cell.value is None:
                        continue
                    key = sheet.title, cell.coordinate
                    if key not in formulas:
                        continue
                    if type(cell.value) not in (int, float) or not isfinite(cell.value):
                        detail = cell.value if cell.data_type == "e" else "expected a numeric result"
                        raise ExcelError(f"Calculation failed at {sheet.title}!{cell.coordinate}: {detail}")
                    results[key] = cell.value
    finally:
        book.close()
        stream.seek(0)
    if results.keys() != formulas.keys():
        name, address = next(iter(formulas.keys() - results.keys()))
        raise ExcelError(f"No calculated result at {name}!{address}.")
    return results


def with_calculated_values(source, specs, formulas, design):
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
                    cell.find("{*}v").text = str(results[key])
                    row, col = coordinate_to_tuple(key[1])
                    setting = spec.columns.get(spec.headers[col-1], general)
                    if not setting.width:
                        value = results[key]
                        if setting.total == "count" and row > spec.header_row + len(spec.rows):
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
    if _results(output, names, formulas) != results:
        raise ExcelError("Saved formula results differ from the calculated values.")
    return output
