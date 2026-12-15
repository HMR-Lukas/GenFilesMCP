"""Render structured MCP table elements as editable Word tables."""

from itertools import accumulate, pairwise

from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips

from utils.pydantic_models_arguments import Table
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


def _contrast(fill):
    red, green, blue = rgb(fill)
    return "151515" if red * 299 + green * 587 + blue * 114 > 150000 else "FFFFFF"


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
    if spec.caption:
        paragraph = doc.add_paragraph(spec.caption, style="Caption")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.keep_with_next = True

    table = doc.add_table(rows=0, cols=len(spec.table_headers))
    table.style = spec.style or reference_style or "Light List Accent 1"
    header = spec.header_color or layout.accent_color
    border = spec.border_color or layout.accent_color
    if border:
        _borders(table, border)
    formats = {(entry.row, entry.column): entry for entry in spec.cell_formats}
    for index, data in enumerate([spec.table_headers, *spec.table_rows]):
        row = table.add_row()
        if not spec.allow_row_split:
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if index == 0 and spec.repeat_header:
            row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        if spec.row_heights_cm and spec.row_heights_cm[index] is not None:
            row.height = Cm(spec.row_heights_cm[index])
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for col, cell in enumerate(row.cells):
            custom = formats.get((index, col))
            fill = header if index == 0 else (spec.stripe_color if index % 2 == 0 else None)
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
            if custom and custom.alignment:
                paragraph.alignment = WD_ALIGN_PARAGRAPH[custom.alignment.upper()]
            elif spec.column_alignments:
                paragraph.alignment = WD_ALIGN_PARAGRAPH[spec.column_alignments[col].upper()]
            color = layout.text_color
            if index == 0:
                color = spec.header_text_color or (_contrast(fill) if fill else None)
            if custom and custom.fill:
                color = _contrast(fill)
            if custom and custom.color:
                color = custom.color
            for run in paragraph.runs:
                format_font(run.font, font, spec.font_size_pt or layout.font_size_pt, color)
                if index == 0 and header:
                    run.bold = True
                if custom and custom.bold is not None:
                    run.bold = custom.bold

    if widths or spec.cell_widths_cm:
        _set_grid(table, widths, spec.cell_widths_cm)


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
