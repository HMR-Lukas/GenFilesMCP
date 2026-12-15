"""Use the same paragraph indices and cell coordinates for inspection and review."""

from docx.table import Table


def _cells(row):
    # Word repeats horizontally merged cells for each grid column. Expose a
    # single address per visible cell, including rows with different widths.
    previous = None
    for cell in row.cells:
        if cell._tc is not previous:
            yield cell
            previous = cell._tc


def list_blocks(doc):
    blocks = []
    paragraph_index = table_index = 0
    for part in doc.iter_inner_content():
        if isinstance(part, Table):
            rows = []
            for r, row in enumerate(part.rows):
                rows.append([
                    {"cell": {"table": table_index, "row": r, "column": c}, "text": cell.text}
                    for c, cell in enumerate(_cells(row))
                ])
            blocks.append({"type": "table", "table_index": table_index,
                           "style": part.style.name if part.style else None, "rows": rows})
            table_index += 1
        else:
            if part.text.strip():
                blocks.append({"type": "paragraph", "index": paragraph_index,
                               "style": part.style.name, "text": part.text.strip()})
            # Empty paragraphs still count towards the legacy Word paragraph index.
            paragraph_index += 1
    return blocks


def _target(paragraphs, tables, item):
    if (item.index is None) == (item.cell is None):
        raise ValueError("Provide either index or cell from list_docx_elements.")
    if item.index is not None:
        if not 0 <= item.index < len(paragraphs):
            raise ValueError("Paragraph index is out of range.")
        return [paragraphs[item.index]]

    address = item.cell
    if min(address.table, address.row, address.column) < 0:
        raise ValueError("Cell coordinates must be zero-based and nonnegative.")
    try:
        row = tables[address.table].rows[address.row]
        return list(_cells(row))[address.column].paragraphs
    except IndexError:
        raise ValueError("Cell address is out of range.") from None


def apply_comments(doc, comments, author):
    paragraphs, tables = doc.paragraphs, doc.tables
    rejected = []
    for position, item in enumerate(comments):
        try:
            if not item.comment.strip():
                raise ValueError("Comment text is empty.")
            target = _target(paragraphs, tables, item)
            runs = [run for paragraph in target for run in paragraph.runs if run.text.strip()]
            if not runs:
                raise ValueError("Target has no commentable text.")
            doc.add_comment(runs=runs, text=item.comment, author=author)
        except ValueError as exc:
            rejected.append({"position": position, "reason": str(exc)})
    return {"applied": len(comments) - len(rejected), "rejected": rejected}
