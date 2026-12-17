"""Render structured MCP table elements as editable Word tables."""

import re
from itertools import accumulate, pairwise

from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips

from utils.pydantic_models_arguments import Table
from utils.word_design import Margins
from utils.word_layout import format_font, rgb, set_cell_fill, text_width


def _borders(table, color):
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "6")
        edge.set(qn("w:color"), str(rgb(color)))
        borders.append(edge)
    table._tbl.tblPr.insert_element_before(borders, "w:tblLayout", "w:tblLook")


def _property(parent, name, before=()):
    prop = parent.find(qn(name))
    if prop is None:
        prop = OxmlElement(name)
        if before:
            parent.insert_element_before(prop, *before)
        else:
            parent.append(prop)
    return prop


def apply_cell_layout(cell, options, padding=None):
    if options and options.vertical_alignment:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT[options.vertical_alignment.upper()]
    if options and options.padding_cm is not None:
        padding = options.padding_cm
    if padding is not None:
        margin = _property(cell._tc.get_or_add_tcPr(), "w:tcMar", ("w:textDirection", "w:vAlign"))
        for side in ("top", "left", "bottom", "right"):
            distance = getattr(padding, side) if isinstance(padding, Margins) else padding
            if distance is not None:
                edge = _property(margin, "w:" + side)
                edge.set(qn("w:w"), str(Cm(distance).twips))
                edge.set(qn("w:type"), "dxa")
    if options and options.borders:
        borders = _property(cell._tc.get_or_add_tcPr(), "w:tcBorders", ("w:shd", "w:tcMar", "w:vAlign"))
        for side in ("top", "left", "bottom", "right"):
            border = getattr(options.borders, side)
            if border:
                edge = _property(borders, "w:" + side)
                edge.attrib.clear()
                edge.set(qn("w:val"), "nil" if border.style == "none" else border.style)
                edge.set(qn("w:sz"), str(round(border.width_pt * 8)))
                edge.set(qn("w:color"), str(rgb(border.color)))


def _contrast(fill):
    red, green, blue = rgb(fill)
    return "151515" if red * 299 + green * 587 + blue * 114 > 150000 else "FFFFFF"


def _report_columns(spec, available):
    """Use robust lengths so one long note cannot crowd out adjacent columns."""
    weights, alignments = [], []
    for header, cells in zip(spec.table_headers, zip(*spec.table_rows)):
        values = [v.strip() for v in cells if v.strip() not in ("", "-", "\u2013", "\u2014")]
        numeric = bool(values) and all(re.fullmatch(
            r"(?:[$\u20ac\u00a3]\s*)?[+\u2212-]?\d[\d.,' \u00a0]*(?:%|\u20ac|[$\u00a3]|EUR|USD|kg|cm|m|g|h)?", v
        ) for v in values)
        lengths = sorted(len(v) for v in values) or [0]
        typical = lengths[round((len(lengths) - 1) * 0.85)]
        weight = max(10, min(22, len(header)+2), min(36, typical+2))
        weights.append(weight)
        alignments.append("right" if numeric else "left")
    total = sum(weights)
    return [available*w/total for w in weights], alignments


def add_word_table(doc, item, font, columns_body, layout, reference_style=None):
    spec = Table.model_validate({k: v for k, v in item.items() if k not in ("type", "index_element")})
    available = text_width(doc.sections[-1], columns_body)
    widths = spec.column_widths_cm
    fixed = widths or (spec.cell_widths_cm and spec.cell_widths_cm[0])
    if fixed and sum(fixed) > available + 1e-6:
        raise ValueError(
            f"Table width {sum(fixed):g} cm exceeds the available {available:.3f} cm. "
            "Reduce the fixed widths or replace column_widths_cm and cell_widths_cm with column_weights."
        )
    if spec.column_weights:
        total = sum(spec.column_weights)
        widths = [available * (weight / total) for weight in spec.column_weights]
    report = layout.preset == "report" and not reference_style
    alignments = spec.column_alignments
    if report:
        automatic, inferred = _report_columns(spec, available)
        if not widths and not spec.cell_widths_cm:
            widths = automatic
        alignments = alignments or inferred
    if spec.caption:
        paragraph = doc.add_paragraph(spec.caption, style="Caption")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT if report else WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.keep_with_next = True

    table = doc.add_table(rows=0, cols=len(spec.table_headers))
    table.style = spec.style or reference_style or ("Normal Table" if report else "Light List Accent 1")
    header = spec.header_color or layout.accent_color
    border = spec.border_color or layout.accent_color
    if report and not spec.border_color and not spec.style:
        border = "D8E1E5"
    if border:
        _borders(table, border)
    stripe = spec.stripe_color or ("F2F6F7" if report and not spec.style else None)
    crosses_header = any(m.row == 0 and m.end_row for m in spec.merge_cells)
    repeat = report and not crosses_header if spec.repeat_header is None else spec.repeat_header
    formats = {(entry.row, entry.column): entry for entry in spec.cell_formats}
    for index, data in enumerate([spec.table_headers, *spec.table_rows]):
        row = table.add_row()
        if not spec.allow_row_split:
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if index == 0 and repeat:
            row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        if spec.row_heights_cm and spec.row_heights_cm[index] is not None:
            row.height = Cm(spec.row_heights_cm[index])
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for col, cell in enumerate(row.cells):
            custom = formats.get((index, col))
            fill = header if index == 0 else (stripe if index % 2 == 0 else None)
            if custom and custom.fill:
                fill = custom.fill
            if fill:
                set_cell_fill(cell, fill)
            cell.text = data[col]
            paragraph = cell.paragraphs[0]
            if header:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                paragraph.paragraph_format.space_before = Pt(4)
                paragraph.paragraph_format.space_after = Pt(4)
            if report:
                paragraph.paragraph_format.line_spacing = 1.05
                if index == 0:
                    paragraph.paragraph_format.keep_with_next = True
            apply_cell_layout(cell, custom, spec.cell_padding_cm)
            if custom and custom.alignment:
                paragraph.alignment = WD_ALIGN_PARAGRAPH[custom.alignment.upper()]
            elif alignments:
                paragraph.alignment = WD_ALIGN_PARAGRAPH[alignments[col].upper()]
            color = layout.text_color
            if index == 0:
                color = spec.header_text_color or (_contrast(fill) if fill else None)
            if custom and custom.fill:
                color = _contrast(fill)
            if custom and custom.color:
                color = custom.color
            for run in paragraph.runs:
                format_font(run.font, font, spec.font_size_pt or (min(10.5, layout.font_size_pt) if report else layout.font_size_pt), color)
                if index == 0 and header:
                    run.bold = True
                if custom and custom.bold is not None:
                    run.bold = custom.bold

    if widths or spec.cell_widths_cm:
        _set_grid(table, widths, spec.cell_widths_cm)
    if spec.merge_cells:
        cells = [row.cells for row in table.rows]
        for region in spec.merge_cells:
            last = cells[region.end_row if region.end_row is not None else region.row]
            cells[region.row][region.column].merge(last[region.end_column if region.end_column is not None else region.column])


def _set_grid(table, widths, overrides):
    layouts = []
    for values in overrides or [None] * len(table.rows):
        # Round cumulative positions so fractional widths share boundaries.
        edges = [Cm(x).twips for x in accumulate(values or widths, initial=0)]
        if any(a >= b for a, b in pairwise(edges)):
            raise ValueError("Widths must be at least one Word twip.")
        layouts.append(edges)

    # Word uses one shared grid. A cell spans any extra grid lines introduced
    # by other rows, so its borders can differ from the borders above it.
    positions = sorted({x for edges in layouts for x in edges})
    indices = {x: i for i, x in enumerate(positions)}
    table.autofit = False
    grid = table._tbl.tblGrid
    for column in grid.gridCol_lst:
        grid.remove(column)
    for left, right in pairwise(positions):
        grid.add_gridCol().w = Twips(right - left)
    for row, edges in zip(table.rows, layouts):
        for cell, (left, right) in zip(row._tr.tc_lst, pairwise(edges), strict=True):
            cell.width = Twips(right - left)
            cell.grid_span = indices[right] - indices[left]
