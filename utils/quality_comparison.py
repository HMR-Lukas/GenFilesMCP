"""Conservative text and table comparisons. Never modify the source document."""

from collections import Counter, defaultdict
import re
import unicodedata
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree
from utils.powerpoint_quality import check_slides


def _tokens(text):
    text = unicodedata.normalize("NFKC", text).casefold().replace("\xad", "")
    return re.findall(r"\d+(?:[.,]\d+)+|\w+|[€$£%]", text)


def _xml(archive, name):
    return etree.fromstring(archive.read(name), parser=etree.XMLParser(resolve_entities=False, no_network=True))


def _text(element, tag):
    breaks = {qn("w:br"), qn("w:cr"), qn("w:tab")}
    return "".join(" " if node.tag in breaks else node.text or "" for node in element.iter(tag, *breaks))


def _word(archive, expected, requested, tables, skipped):
    body = _xml(archive, "word/document.xml").find(qn("w:body"))
    styles = {}
    if "word/styles.xml" in archive.namelist():
        styles = {s.get(qn("w:styleId")): s for s in _xml(archive, "word/styles.xml").findall(qn("w:style"))}

    def family(element):
        fonts = element.find(qn("w:rPr") + "/" + qn("w:rFonts"))
        return fonts.get(qn("w:ascii")) if fonts is not None else None

    for paragraph in body.iter(qn("w:p")):
        expected.update(_tokens(_text(paragraph, qn("w:t"))))
        style = paragraph.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        key = style.get(qn("w:val")) if style is not None else "Normal"
        inherited = family(styles[key]) if key in styles else None
        for run in paragraph.iter(qn("w:r")):
            if run.find(qn("w:t")) is not None:
                font = family(run) or inherited
                if font:
                    requested.add(font)
    for table in body.findall(qn("w:tbl")):
        rows = table.findall(qn("w:tr"))
        if not rows:
            continue
        header = rows[0].find(qn("w:trPr") + "/" + qn("w:tblHeader"))
        repeat = header is not None and header.get(qn("w:val")) not in ("0", "false", "off")
        values = []
        for row in rows:
            values.append([_tokens(" ".join(_text(p, qn("w:t")) for p in cell.iter(qn("w:p"))))
                           for cell in row.findall(qn("w:tc"))])
        tables.append((values, repeat))
    if body.find(".//" + qn("w:tbl") + "//" + qn("w:tbl")) is not None:
        skipped.append("nested_table_geometry")


def _word_chart_labels(archive, actual, report):
    """Check cached categories against extracted PDF text without opening workbooks."""
    parts = [n for n in archive.namelist() if re.fullmatch(r"word/charts/chart[0-9]+\.xml", n)]
    if not parts:
        return
    if len(parts) > 12:
        report["unverified"].append("word_chart_limit")
    report["unverified"].append("word_chart_geometry_and_values")
    checks = []
    remaining = actual.copy()
    for part in parts[:12]:
        chart = _xml(archive, part)
        categories = chart.find(".//{*}ser/{*}cat/{*}strRef/{*}strCache")
        if categories is None:
            report["unverified"].append("word_chart_without_cached_categories")
            continue
        labels = [v.text for v in categories.iterfind("{*}pt/{*}v") if v.text]
        if len(labels) > 100 or not labels:
            report["unverified"].append("word_chart_category_count")
            continue
        missing = []
        for label in labels:
            tokens = Counter(_tokens(label))
            if tokens - remaining:
                missing.append(label[:60])
            remaining.subtract(tokens)
        checks.append({"part": part, "categories": len(labels), "missing": len(missing)})
        if missing:
            report["warnings"].append({"code": "check_chart_labels", "part": part, "examples": missing[:5]})
    report["chart_labels"] = checks


def _spreadsheet(archive, expected, skipped):
    strings = []
    if "xl/sharedStrings.xml" in archive.namelist():
        strings = [_text(n, "{*}t") for n in _xml(archive, "xl/sharedStrings.xml").iter("{*}si")]
    for name in archive.namelist():
        if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
            continue
        for cell in _xml(archive, name).iter("{*}c"):
            kind = cell.get("t")
            if cell.find("{*}f") is not None:
                skipped.append("formula_results")
                continue
            value = cell.findtext("{*}v") or ""
            if kind == "s":
                value = strings[int(value)]
            elif kind == "inlineStr":
                value = _text(cell, "{*}t")
            elif kind in ("b", "e", "d") or (cell.get("s") and kind in (None, "n")):
                skipped.append("formatted_or_special_cells")
                continue
            expected.update(_tokens(value))
    skipped.append("worksheet_cell_positions")


def _table_check(tables, pages, positions, warnings, skipped):
    results = []
    for index, (rows, repeat) in enumerate(tables):
        checked, uncertain, issue_rows, page_numbers = 0, 0, [], set()
        # A price may be centered beside a two-line key. Limit vertical tolerance
        # to half the distance to the nearest key on the same page.
        anchors = [next((positions[t][0] for t in (cells[0] if cells else [])
                         if len(positions[t]) == 1), None) for cells in rows[1:]]
        by_page = defaultdict(list)
        for anchor in anchors:
            if anchor:
                by_page[anchor[0]].append(anchor[2])
        tolerance = {}
        for page, heights in by_page.items():
            ordered = [-float("inf"), *sorted(heights), float("inf")]
            for prev, y, following in zip(ordered, ordered[1:], ordered[2:]):
                tolerance[page, y] = min(16, 0.49 * (y - prev), 0.49 * (following - y))
        for row_number, (cells, anchor) in enumerate(zip(rows[1:], anchors), 1):
            if anchor is None or len(cells) < 2:
                uncertain += 1
                continue
            page, x, y = anchor
            page_numbers.add(page)
            row_tokens = Counter(t for cell in cells for t in cell)
            if any(pages[page][t] < n for t, n in row_tokens.items()):
                issue_rows.append({"row": row_number, "page": page, "reason": "missing_or_split"})
                continue
            # A single numeric value in the final column can also be checked vertically.
            values = [t for t in cells[-1] if t[0].isdigit()]
            if len(values) == 1:
                matches = positions[values[0]]
                if len(matches) > 200:
                    uncertain += 1
                    continue
                if not any(p == page and xx > x and abs(yy-y) <= tolerance[page, y] for p, xx, yy in matches):
                    issue_rows.append({"row": row_number, "page": page, "reason": "check_value_alignment"})
                    continue
            checked += 1
        if issue_rows:
            warnings.append({"code": "check_table_rows", "table": index, "count": len(issue_rows),
                             "examples": issue_rows[:8]})
        if uncertain:
            skipped.append("ambiguous_table_rows")
        if repeat:
            header = Counter(t for cell in rows[0] for t in cell)
            if not header or not page_numbers:
                skipped.append("header_positions")
            missing = [n for n in sorted(page_numbers) if header - pages[n]]
            if missing:
                warnings.append({"code": "missing_repeated_header", "table": index, "pages": missing})
        results.append({"table": index, "data_rows": len(rows)-1, "matched": checked,
                        "unverified": uncertain, "flagged": len(issue_rows), "pages": sorted(page_numbers),
                        "repeat_header": repeat})
    return results


def _font_key(name):
    return re.sub(r"[\W_]", "", name.casefold())


def compare_content(rendered, fonts, source, extension, complete=True, slide_boxes=None, contrast=None):
    warnings, skipped = [], []
    pages, positions = {}, defaultdict(list)
    actual = Counter()
    for number, words in enumerate(rendered, 1):
        counts = Counter()
        for word, x, y in words:
            for token in _tokens(word):
                counts[token] += 1
                positions[token].append((number, x, y))
        pages[number] = counts
        actual.update(counts)
        if not counts:
            skipped.append(f"no_extractable_text_page_{number}")
    report = {"warnings": warnings, "unverified": skipped}
    if not complete:
        skipped.append("page_limit_source_comparison_skipped")
    if source is None:
        skipped.append("no_office_reference")
    if not complete or source is None:
        return report

    expected, requested, tables = Counter(), set(), []
    with ZipFile(source) as archive:
        if extension == "docx":
            _word(archive, expected, requested, tables, skipped)
            _word_chart_labels(archive, actual - expected, report)
        elif extension == "xlsx":
            _spreadsheet(archive, expected, skipped)
        elif extension == "pptx":
            try:
                check_slides(source, warnings, skipped, slide_boxes, contrast)
            except Exception:
                skipped.append("slide_geometry_unavailable")
            slides = [n for n in archive.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
            if len(slides) != len(pages):
                warnings.append({"code": "slide_page_count", "slides": len(slides), "pages": len(pages)})
            for name in slides:
                slide = _xml(archive, name)
                for paragraph in slide.iter("{*}p"):
                    expected.update(_tokens(_text(paragraph, "{*}t")))
                for font in slide.iter("{*}latin"):
                    if font.get("typeface") and not font.get("typeface").startswith("+"):
                        requested.add(font.get("typeface"))
    missing = expected - actual
    report["text"] = {"expected_tokens": expected.total(), "missing_tokens": missing.total()}
    if not expected:
        skipped.append("no_source_text")
    if missing:
        warnings.append({"code": "source_text_not_found", "examples": [t[:60] for t in list(missing)[:10]]})
    if tables:
        report["tables"] = _table_check(tables[:50], pages, positions, warnings, skipped)
        if len(tables) > 50:
            skipped.append("table_limit")
    if not requested:
        skipped.append("no_explicit_font_reference")
    pdf_names = [_font_key(name) for name in fonts]
    if len(requested) > 200 or len(fonts) > 200:
        skipped.append("font_count_limit")
        return report
    absent = [name[:100] for name in sorted(requested) if not any(n.startswith(_font_key(name)) for n in pdf_names)]
    if absent:
        warnings.append({"code": "possible_font_substitution", "families": absent[:25]})
    report["unverified"] = sorted(set(skipped))
    return report
