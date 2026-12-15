"""Render structured MCP table elements as editable Word tables."""

from itertools import accumulate, pairwise

from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Twips

from utils.pydantic_models_arguments import Table


def add_word_table(doc, item, font, columns_body):
    spec = Table.model_validate(item)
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

    widths = spec.column_widths_cm
    if spec.column_weights:
        available = sum(column.width.cm for column in table.columns)
        if columns_body == 2:
            # Word's default gap between two text columns is half an inch.
            available = (available - 1.27) / 2
        total = sum(spec.column_weights)
        widths = [available * (weight / total) for weight in spec.column_weights]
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
