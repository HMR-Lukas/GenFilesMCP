"""Extend a native Excel table into free rows without shifting unrelated cells."""
import re
from zipfile import ZipFile

from lxml import etree
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.utils import coordinate_to_tuple, get_column_letter, range_boundaries, quote_sheetname

from utils.excel_columns import FormulaCell
from utils.excel_edit import MAX_AREA, NS, _check_dropdown, _typed_value, _write
from utils.excel_formulas import TOKEN
from utils.excel_read import ExcelError, _bounds, _root


def _update_references(package, sheet, bounds, last, count, targets):
    """Expand complete data ranges and follow moved totals, including absolute references."""
    left, header, right, bottom = bounds
    updated = []
    for owner in package.sheets.values():
        def replace(match):
            token = match.group()
            if match.lastgroup != "ref":
                return token
            name, sep, ref = token.rpartition("!")
            target = name[1:-1].replace("''", "'") if name.startswith("'") else name
            if (target if sep else owner.name) != sheet.name:
                return token
            x, y, end, stop = range_boundaries(ref)
            if end < left or x > right:
                return token
            full = ":" in ref and y == header+1 and stop == last
            # A running sum ends at its own row. Translator extends only the new rows.
            if (full and owner is sheet and row == last and left <= col <= right
                    and re.fullmatch(r"SUM\(\$[A-Z]+\$\d+:[A-Z]+\d+\)", f.text, re.I)):
                return token
            moved = bottom != last and stop == bottom
            if not (full or moved):
                return token
            if x < left or end > right:
                raise ExcelError("A formula spans both table and non-table columns.")
            if moved and y == bottom:
                return name + sep + re.sub(r"[0-9]+", str(bottom+count), ref)
            return re.sub(r"[0-9]+$", str(stop+count), token)

        for address, cell in owner.cells.items():
            f = cell.find(NS+"f")
            if f is None or not f.text:
                continue
            if len(f.text) > 400:
                raise ExcelError(f"Unsupported formula length at {owner.name}!{address}.")
            row, col = coordinate_to_tuple(address)
            rewritten = TOKEN.sub(replace, f.text)
            if rewritten == f.text:
                continue
            if owner.locked:
                raise ExcelError("A protected sheet references the changing table.")
            if owner is sheet and header < row <= last and left <= col <= right:
                raise ExcelError("A data row references the whole table or its totals. Review manually.")
            f.text = rewritten
            owner.dirty = True
            targets.add((owner.name, address))
            destination = f"{get_column_letter(col)}{row+count}" if owner is sheet and row == bottom and last < bottom else address
            updated.append(f"{owner.name}!{destination}")
    return updated


def _check_layout(package, sheet, table, bounds, count, last):
    left, header, right, bottom = bounds
    if (sheet.locked or table.tag != NS+"table" or int(table.get("headerRowCount", 1)) != 1 or last <= header
            or bottom-last not in (0, 1) or bottom != sheet.max_row or right > sheet.max_column
            or len(sheet.tables) != 1 or any(n > bottom for n in sheet.rows)):
        raise ExcelError("Choose one unprotected table with data at the bottom of its worksheet.")
    if (bottom+count > 1048576 or right > 16384 or (right-left+1)*count > 1000
            or sum(s.max_row*s.max_column for s in package.sheets.values()) + count*sheet.max_column > MAX_AREA):
        raise ExcelError("Expansion exceeds the 1000 new cell or 100000 workbook cell limit.")
    sheet_id = str(list(package.sheets).index(sheet.name))
    if any(name != "_xlnm.Print_Titles" and not (name in ("_xlnm._FilterDatabase", "_xlnm.Print_Area")
                                                and local not in (None, sheet_id))
           for name, local in package.defined_names):
        raise ExcelError("Defined ranges require manual review before expanding this table.")
    for tag in ("autoFilter", "drawing", "legacyDrawing", "hyperlinks", "extLst"):
        if sheet.root.find(NS+tag) is not None:
            raise ExcelError(f"Expansion requires a sheet without {tag}.")
    if any(d >= header and a <= right and c >= left for a, b, c, d in sheet.merges):
        raise ExcelError("Merged cells overlap the table.")
    if any(table.find(".//"+NS+t) is not None for t in ("sortState", "filterColumn", "extLst")):
        raise ExcelError("Clear active filters and sort settings before appending.")
    if any(n not in sheet.rows for n in range(header, bottom+1)):
        raise ExcelError("Table contains missing rows.")
    if last < bottom and any(not left <= coordinate_to_tuple(c.get("r"))[1] <= right
                             for c in sheet.rows[bottom].findall(NS+"c")):
        raise ExcelError("Other cells share the totals row.")


def _extend_rules(sheet, bounds, last, rows):
    left, header, right, _ = bounds
    for rule in (sheet.root.findall(NS+"conditionalFormatting") +
                 sheet.root.findall("{*}dataValidations/{*}dataValidation")):
        ref = rule.get("sqref", "")
        x, start, end, stop = _bounds(ref)
        if x != end or not left <= x <= right or start != header+1 or stop != last:
            raise ExcelError("Only rules covering one complete data column can expand.")
        if rule.tag == NS+"dataValidation":
            for i, record in enumerate(rows, last+1):
                _check_dropdown(rule, record[x-left], f"{sheet.name}!{get_column_letter(x)}{i}")
        elif any(item.get("type") not in ("dataBar", "colorScale", "cellIs", "iconSet")
                 for item in rule.findall(NS+"cfRule")):
            raise ExcelError("Unsupported conditional formatting for expansion.")
        letter = get_column_letter(x)
        rule.set("sqref", f"{letter}{start}:{letter}{stop+len(rows)}")


def _extend_charts(package, sheet, bounds, last, count):
    left, header, right, _ = bounds
    prefix = quote_sheetname(sheet.name) + "!"
    with ZipFile(package.source) as archive:
        for path in package.parts:
            if not path.startswith("xl/charts/"):
                continue
            if not re.fullmatch(r"xl/charts/chart[0-9]+\.xml", path):
                raise ExcelError("Unsupported chart parts for table expansion.")
            root = _root(archive, path)
            if (root.find(".//{*}numCache") is not None or root.find(".//{*}strCache") is not None
                    or not root.findall(".//{*}ser")):
                raise ExcelError("Only linked charts without external caches can expand.")
            limit = 12 if root.find(".//{*}pieChart") is not None else 1000
            if last-header+count > limit:
                raise ExcelError("Expansion exceeds the chart category limit.")
            for series in root.findall(".//{*}ser"):
                for tag in ("cat", "val"):
                    f = series.find("{*}"+tag+"/{*}*/{*}f")
                    if f is None or not (f.text or "").startswith(prefix):
                        raise ExcelError("Chart must reference this table directly.")
                    x, start, end, stop = range_boundaries(f.text[len(prefix):])
                    if not (left <= x == end <= right and start == header+1 and stop == last):
                        raise ExcelError("Only complete table series can expand.")
                    col = get_column_letter(x)
                    f.text = f"{prefix}${col}${start}:${col}${last+count}"
            package.updated_charts[path] = root


def expand_table(package, operation, targets):
    sheet = package.sheets.get(operation.sheet)
    matches = [(p, t) for p, t in sheet.table_parts.items()
               if t.get("displayName") == operation.table_name] if sheet else []
    if len(matches) != 1:
        raise ExcelError("Choose an exact sheet and native table name from inspect_xlsx.")
    path, table = matches[0]
    if not path.startswith("xl/tables/") or sum(path in s.table_parts for s in package.sheets.values()) != 1:
        raise ExcelError("Expected a unique table definition.")
    old = table.get("ref")
    bounds = _bounds(old)
    left, header, right, bottom = bounds
    count = len(operation.rows)
    last = bottom - int(table.get("totalsRowCount", 0))
    _check_layout(package, sheet, table, bounds, count, last)
    fields = table.findall("{*}tableColumns/{*}tableColumn")
    if len(fields) != right-left+1 or any(len(row) != len(fields) for row in operation.rows):
        raise ExcelError("Each appended row must match the table width.")
    _extend_rules(sheet, bounds, last, operation.rows)
    _extend_charts(package, sheet, bounds, last, count)
    updated = _update_references(package, sheet, bounds, last, count, targets)
    data = sheet.root.find(NS+"sheetData")
    if bottom != last:
        total_row = sheet.rows.pop(bottom)
        total_row.set("r", str(bottom+count))
        sheet.rows[bottom+count] = total_row
        for cell in total_row.findall(NS+"c"):
            old_addr = cell.get("r")
            addr = re.sub(r"[0-9]+$", str(bottom+count), old_addr)
            sheet.cells.pop(old_addr)
            cell.set("r", addr)
            sheet.cells[addr] = cell
            targets.update(((sheet.name, old_addr), (sheet.name, addr)))

    for index, values in enumerate(operation.rows, 1):
        number = last + index
        # Repeat alternating fills if the table has two or more sample rows.
        sample = last - (index % 2 if last-header >= 2 else 0)
        template = sheet.rows[sample]
        attrs = {k: v for k, v in template.attrib.items() if k in ("ht", "customHeight", "s", "customFormat")}
        row = etree.Element(NS+"row", r=str(number), **attrs)
        if bottom != last:
            total_row.addprevious(row)
        else:
            data.append(row)
        sheet.rows[number] = row
        for col, (field, value) in enumerate(zip(fields, values), left):
            letter = get_column_letter(col)
            address = f"{letter}{number}"
            cell = etree.SubElement(row, NS+"c", r=address)
            source = sheet.cells.get(f"{letter}{sample}")
            if source is not None and source.get("s"):
                cell.set("s", source.get("s"))
            calculated = field.find(NS+"calculatedColumnFormula")
            if calculated is not None:
                if value is not None:
                    raise ExcelError(f"Pass null for calculated column {field.get('name')}.")
                previous = sheet.cells.get(f"{letter}{last}")
                formula = previous.findtext(NS+"f") if previous is not None else None
                if not formula:
                    raise ExcelError(f"Missing sample formula in {letter}{last}.")
                try:
                    translated = Translator("="+formula, origin=f"{letter}{last}").translate_formula(address)
                except (TranslatorError, ValueError):
                    raise ExcelError(f"Cannot extend formula to {address}.") from None
                value = FormulaCell(formula=translated[1:])
            _write(cell, _typed_value(package, cell, value))
            sheet.cells[address] = cell
            targets.add((sheet.name, address))

    sheet.max_row += count
    sheet.dirty = True
    start = f"{get_column_letter(left)}{header}"
    table.set("ref", f"{start}:{get_column_letter(right)}{bottom+count}")
    auto = table.find(NS+"autoFilter")
    if auto is not None:
        auto.set("ref", f"{start}:{get_column_letter(right)}{last+count}")
    dimension = sheet.root.find(NS+"dimension")
    if dimension is not None:
        dimension.set("ref", f"{dimension.get('ref').split(':')[0]}:{get_column_letter(sheet.max_column)}{sheet.max_row}")
    package.updated_tables[path] = table
    return dict(sheet=sheet.name, table_name=operation.table_name, previous_range=old, range=table.get("ref"),
                rows_added=count, adjusted_formulas=updated[:100], adjusted_formula_count=len(updated),
                adjusted_chart_count=len(package.updated_charts))
