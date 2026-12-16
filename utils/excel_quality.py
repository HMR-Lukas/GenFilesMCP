"""Per-sheet XLSX checks against the actual PDF, with explicit coverage limits."""
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
import re
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils import coordinate_to_tuple, get_column_letter, range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from utils.excel_edit import Package, NS, _differences
from utils.excel_read import _links, _relationship_id, _root, _value
from utils.quality_comparison import _tokens


def _cell_tokens(text):
    # Keep minus signs on numeric values. Generic document tokenization drops punctuation.
    return _tokens(re.sub(r"(?<!\w)[−-](?=\d)", "negative_sign ", text))


def _display(value, kind, code, mac):
    if kind == "text":
        return value
    if kind == "date_serial" and code == "dd.mm.yyyy":
        return from_excel(value, MAC_EPOCH if mac else WINDOWS_EPOCH).strftime("%d.%m.%Y")
    if kind != "number":
        return None
    if code == "General":
        return str(value) if type(value) is int else f"{value:.15g}"
    match = re.fullmatch(r'(#,##0|0)(?:\.(0+))?(%| "(?:€|£|\$|CHF)")?', code or "")
    if not match:
        return None
    places = len(match[2] or "")
    percent = match[3] == "%"
    try:
        rounded = (Decimal(str(value)) * (100 if percent else 1)).quantize(
            Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return None
    grouping = "," if match[1] == "#,##0" else ""
    return f"{rounded:{grouping}.{places}f}" + (match[3] or "").replace('"', "")


def _chart_box(anchor, sheet):
    """Project Excel anchor offsets into approximate pixels for overlap checks."""
    def point(node):
        col, row = int(node.findtext("{*}col")), int(node.findtext("{*}row"))
        width = col * 64
        for item in sheet.root.findall("{*}cols/{*}col"):
            n = max(0, min(int(item.get("max")), col) - int(item.get("min")) + 1)
            width += n * (float(item.get("width", "9.14"))*7 - 64)
        return (width + int(node.findtext("{*}colOff", "0"))/9525,
                row*20 + int(node.findtext("{*}rowOff", "0"))/9525)

    start, stop, extent = (anchor.find("{*}"+tag) for tag in ("from", "to", "ext"))
    if start is None:
        return None
    x, y = point(start)
    if stop is not None:
        return (x, y, *point(stop))
    if extent is not None:
        return (x, y, x+int(extent.get("cx"))/9525, y+int(extent.get("cy"))/9525)
    return None


def _series_state(package, ref):
    if not ref:
        return "unsupported"
    if "#REF!" in ref:
        return "broken"
    name, sep, area = ref.rpartition("!")
    if not sep or "[" in name:
        return "unsupported"
    if name.startswith("'"):
        name = name[1:-1].replace("''", "'")
    if name not in package.sheets:
        return "broken"
    try:
        x, y, right, bottom = range_boundaries(area)
    except ValueError:
        return "unsupported"
    if not all((x, y, right, bottom)) or right != x or bottom-y > 10000:
        return "unsupported"
    sheet = package.sheets[name]
    if x > sheet.max_column or y > sheet.max_row:
        return "broken"
    unknown = False
    for row in range(y, bottom+1):
        cell = sheet.cells.get(f"{get_column_letter(x)}{row}")
        if cell is not None:
            kind, value = _value(cell, package.strings)
            if kind == "number":
                return "ok"
            if cell.find(NS+"f") is not None and value is None:
                unknown = True
    return "unsupported" if unknown else "empty"


def _charts(archive, package, sheet, actual, warn, skipped):
    boxes = []
    count = 0
    links = _links(archive, sheet.path)
    for drawing in sheet.root.findall(NS+"drawing"):
        path = links.get(_relationship_id(drawing))
        if not path or path not in package.parts:
            warn("missing_drawing")
            continue
        chart_links = _links(archive, path)
        for anchor in _root(archive, path):
            node = anchor.find(".//{*}chart")
            if node is None:
                continue
            if count >= 12:
                skipped.add("chart_limit")
                return count
            count += 1
            box = _chart_box(anchor, sheet)
            if box:
                x, y, right, bottom = box
                if x >= right or y >= bottom:
                    warn("invalid_chart_size", chart=count)
                for index, (a, b, c, d) in boxes:
                    if min(right, c)-max(x, a) > 5 and min(bottom, d)-max(y, b) > 5:
                        warn("possible_chart_overlap", charts=[index, count])
                boxes.append((count, box))
            else:
                skipped.add("chart_geometry")
            chart = chart_links.get(_relationship_id(node))
            if not chart or chart not in package.parts:
                warn("missing_chart", chart=count)
                continue
            root = _root(archive, chart)
            title = "".join(t.text or "" for t in root.findall(".//{*}chart/{*}title//{*}t"))
            if title and actual is not None and any(actual[t] < n for t, n in Counter(_cell_tokens(title)).items()):
                warn("chart_title_not_found", chart=count)
            series = root.findall(".//{*}ser")
            if not series:
                warn("empty_chart", chart=count)
            if len(series) > 8:
                skipped.add("chart_series_limit")
            for i, item in enumerate(series[:8], 1):
                state = _series_state(package, item.findtext("{*}val/{*}*/{*}f"))
                if state == "unsupported":
                    skipped.add("chart_data")
                elif state != "ok":
                    warn(state+"_chart_series", chart=count, series=i)
    if count:
        skipped.add("chart_visual_appearance")
    return count


def _row_tokens(tokens):
    # Keep each sign attached to its own numeric field during alignment.
    result = []
    for token in tokens:
        if result and result[-1] == "negative_sign" and token[0].isdigit():
            result[-1] = "-" + token
        else:
            result.append(token)
    return tuple(result)


def _check_rows(rows, rendered, pages, warn, skipped):
    """Match unwrapped rows by a unique leading label and ordered numeric fields."""
    candidates = []
    labels = Counter()
    for cells in rows.values():
        cells.sort()
        _, _, kind, key = cells[0]
        if kind not in ("text", "date_serial"):
            continue
        labels[key] += 1
        if any(c[2] == "number" for c in cells[1:]):
            candidates.append(cells)
    if not candidates:
        return 0
    lines = defaultdict(list)
    for page in pages:
        top = None
        for word, x, y in sorted(rendered[page-1], key=lambda w: w[2]):
            if top is None or y-top > 2:
                top = y
                line = []
                lines[page, top] = line
            line.append((x, word))
    index = defaultdict(list)
    for (page, _), line in lines.items():
        tokens = _row_tokens(t for _, word in sorted(line) for t in _cell_tokens(word))
        if tokens:
            index[tokens[0]].append((page, tokens))

    def shape(tokens):
        return [None if t[0].isdigit() or t.startswith("-") else t for t in tokens]

    checked = 0
    for cells in candidates:
        key = cells[0][3]
        matches = index[key[0]]
        if labels[key] != 1 or len(matches) > 100:
            skipped.add("ambiguous_pdf_rows")
            continue
        found = [(page, line) for page, line in matches if line[:len(key)] == key]
        if len(found) != 1:
            skipped.add("ambiguous_pdf_rows")
            continue
        page, line = found[0]
        # Compare shapes first so wrapping or extra fields cannot shift the columns.
        expected = tuple(t for _, _, _, tokens in cells for t in tokens)
        if shape(line) != shape(expected):
            skipped.add("ambiguous_pdf_rows")
            continue
        actual = iter(line)
        for col, address, kind, field in cells:
            observed = tuple(next(actual) for _ in field)
            if kind == "number":
                checked += 1
                if observed != field:
                    warn("pdf_row_value_mismatch", address=address, column=get_column_letter(col), page=page)
    return checked


def inspect_workbook(source, rendered, outline, complete=True):
    package = Package(source)
    warnings, skipped, sheets = [], set(), []
    if not complete:
        skipped.add("page_limit_source_comparison_skipped")
    words = {page: [w for w, _, _ in content] for page, content in enumerate(rendered, 1)}
    tokens = {p: Counter(t for w in ws for t in _cell_tokens(w)) for p, ws in words.items()}
    for page, content in words.items():
        if any(re.fullmatch(r"#{3,}", w) for w in content):
            warnings.append({"code": "excel_overflow", "page": page})
        if any(re.fullmatch(r"#(?:REF!|DIV/0!|VALUE!|N/A|NAME\?|NUM!|NULL!|SPILL!|CALC!)", w, re.I) for w in content):
            warnings.append({"code": "excel_error_in_pdf", "page": page})
    expected_count = missing_count = 0
    with ZipFile(source) as archive:
        for name, sheet in package.sheets.items():
            pages = outline.get(name, [])
            summary = dict(name=name, visibility=sheet.visibility, pages=pages, formulas=0,
                           formula_results=0, compared_cells=0, missing_cells=0, charts=0, warnings=0)
            sheets.append(summary)

            def warn(code, **details):
                summary["warnings"] += 1
                if len(warnings) < 80:
                    warnings.append(dict(code=code, sheet=name, **details))
                else:
                    skipped.add("warning_limit")

            visible = sheet.visibility == "visible"
            if visible and not pages:
                skipped.add("sheet_page_mapping")
            if visible and not sheet.cells and sheet.root.find(NS+"drawing") is None:
                warn("empty_worksheet")
            actual = Counter() if visible and pages and complete else None
            if actual is not None:
                for p in pages:
                    actual.update(tokens[p])
            remaining = actual.copy() if actual is not None else None
            rows = defaultdict(list)
            hidden = set()
            for col in sheet.root.findall("{*}cols/{*}col"):
                if col.get("hidden") in ("1", "true"):
                    hidden.update(range(max(1, int(col.get("min"))), min(sheet.max_column, int(col.get("max")))+1))
            for address, cell in sheet.cells.items():
                record = package.record(cell)
                kind, value = record["type"], record["value"]
                formula = kind == "formula"
                if formula:
                    summary["formulas"] += 1
                    if "#REF!" in (record["formula"] or "").upper():
                        warn("broken_formula_reference", address=address)
                    kind, value = record["cached_type"], record["cached_value"]
                    if value is None:
                        warn("missing_formula_result", address=address)
                    else:
                        summary["formula_results"] += 1
                if kind == "error":
                    warn("excel_cell_error", address=address, error=str(value)[:32])
                    continue
                if remaining is None or value is None:
                    continue
                row, col = coordinate_to_tuple(address)
                if col in hidden or sheet.rows[row].get("hidden") in ("1", "true"):
                    continue
                display = _display(value, kind, record["number_format"], package.date1904)
                if display is None:
                    skipped.add("unsupported_cell_format")
                    continue
                field = tuple(_cell_tokens(display))
                required = Counter(field)
                if not required:
                    continue
                rows[row].append((col, address, kind, _row_tokens(field)))
                expected_count += required.total()
                summary["compared_cells"] += 1
                missing = 0
                for token, count in required.items():
                    consumed = min(count, remaining[token])
                    missing += count - consumed
                    remaining[token] -= consumed
                if missing:
                    missing_count += missing
                    summary["missing_cells"] += 1
                    code = "formula_result_not_found" if formula else "cell_content_not_found"
                    warn(code, address=address, column=get_column_letter(col))
            summary["row_values_checked"] = _check_rows(rows, rendered, pages, warn, skipped)
            if visible:
                summary["charts"] = _charts(archive, package, sheet, actual, warn, skipped)
            if summary["formulas"]:
                skipped.add("independent_formula_evaluation")
    if expected_count:
        skipped.add("exact_cell_positions")
    return dict(warnings=warnings, unverified=sorted(skipped), sheets=sheets,
                text=dict(expected_tokens=expected_count, missing_tokens=missing_count))


def wider_copy(source, report):
    """Try wider columns only for generated sheets with missing values in the PDF."""
    issues = [w for w in report["warnings"] if w["code"] in ("cell_content_not_found", "formula_result_not_found")]
    if not issues or "warning_limit" in report["unverified"]:
        return None
    package = Package(source)
    widths = {}
    for issue in issues:
        sheet = package.sheets[issue["sheet"]]
        if sheet.root.find(NS+"drawing") is not None:
            continue
        address = issue["address"]
        row, col = coordinate_to_tuple(address)
        if any(a <= col <= c and b <= row <= d for a, b, c, d in sheet.merges):
            continue
        record = package.record(sheet.cells[address])
        value = record.get("cached_value", record["value"])
        kind = record.get("cached_type", record["type"])
        text = _display(value, kind, record["number_format"], package.date1904)
        if not text:
            continue
        column = sheet.root.find(f"{{*}}cols/{{*}}col[@min='{col}']")
        if column is None or int(column.get("max")) != col:
            continue
        old = float(column.get("width"))
        desired = min(100, max(len(line) for line in text.split("\n"))*1.2 + 5)
        if old >= desired:
            continue
        key = (sheet.name, issue["column"])
        widths.setdefault(key, dict(sheet=sheet.name, column=key[1], before=old))["after"] = desired
        column.set("width", str(desired))
        sheet.dirty = True
    if not widths:
        return None
    output = package.save()
    if next(_differences(package, Package(output)), None) is not None:
        raise ValueError("Cell content changed during layout adjustment.")
    return output, list(widths.values())


def improved(before, after):
    """Reject new problems, lost coverage and any change that does not reduce missing content."""
    if not before.get("sheets") or not after.get("sheets"):
        return False
    if not set(after["unverified"]) <= set(before["unverified"]):
        return False
    def problems(report):
        return Counter((w["code"], w.get("sheet"), w.get("address")) for w in report["warnings"])
    def coverage(report):
        return [(s["name"], s["compared_cells"], s["charts"]) for s in report["sheets"]]
    return (coverage(before) == coverage(after) and problems(after) < problems(before)
            and after["text"]["missing_tokens"] < before["text"]["missing_tokens"])
