"""Render structured MCP table elements as editable Word tables."""

from itertools import accumulate, pairwise

from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Twips

from utils.pydantic_models_arguments import Table


def add_word_table(doc, item, font, columns_body):
    spec = Table.model_validate({k: v for k, v in item.items() if k not in ("type", "index_element")})
    section = doc.sections[-1]
    available = section.page_width.cm - section.left_margin.cm - section.right_margin.cm
    if columns_body == 2:
        cols = section._sectPr.find(qn("w:cols"))
        gap = int(cols.get(qn("w:space"), "720")) if cols is not None else 720
        available = (available - Twips(gap).cm) / 2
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
    table.style = spec.style
    for index, data in enumerate([spec.table_headers, *spec.table_rows]):
        row = table.add_row()
        if index == 0 and spec.repeat_header:
            row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        if spec.row_heights_cm and spec.row_heights_cm[index] is not None:
            row.height = Cm(spec.row_heights_cm[index])
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for col, cell in enumerate(row.cells):
            cell.text = data[col]
            paragraph = cell.paragraphs[0]
            if spec.column_alignments:
                paragraph.alignment = WD_ALIGN_PARAGRAPH[spec.column_alignments[col].upper()]
            for run in paragraph.runs:
                run.font.name = font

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
