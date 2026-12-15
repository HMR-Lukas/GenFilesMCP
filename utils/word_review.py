"""Use the same paragraph indices and cell coordinates for inspection and review."""

from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.table import Table, _Cell


def _text(element):
    return "\n".join(p.text for p in element.iter(qn("w:p")) if p.text).strip()


def list_supplementary_content(doc):
    """Include non-body stories and image metadata without inventing edit targets."""
    content = []
    for part in doc.part.package.parts:
        path = str(part.partname)
        if part.content_type.startswith("image/") and path.startswith("/word/"):
            content.append({"type": "image", "part": path, "content_type": part.content_type})
        elif path.startswith(("/word/header", "/word/footer")) and path.endswith(".xml"):
            kind = "header" if path.startswith("/word/header") else "footer"
            content.append({"type": kind, "part": path, "text": _text(parse_xml(part.blob))})
        elif path in ("/word/footnotes.xml", "/word/endnotes.xml", "/word/comments.xml"):
            for entry in parse_xml(part.blob):
                text = _text(entry)
                if text:
                    content.append({"type": entry.tag.split("}")[-1], "id": entry.get(qn("w:id")),
                                    "text": text})
    for tag, kind in (("w:txbxContent", "text_box"), ("w:tbl", "nested_table")):
        for node in doc.element.body.iter(qn(tag)):
            if kind == "nested_table" and node.getparent() is doc.element.body:
                continue
            content.append({"type": kind, "text": _text(node)})
    for equation in doc.element.body.iter(qn("m:oMath")):
        content.append({"type": "equation", "text": "".join(t.text or "" for t in equation.iter(qn("m:t")))})
    for link in doc.element.body.iter(qn("w:hyperlink")):
        rel = doc.part.rels.get(link.get(qn("r:id")))
        content.append({"type": "hyperlink", "text": "".join(t.text or "" for t in link.iter(qn("w:t"))),
                        "target": rel.target_ref if rel else link.get(qn("w:anchor"))})
    return content


def _cells(row):
    # row.cells resolves a vertical continuation to the cell above, which
    # would silently redirect edits. Address physical cells in each row.
    for node in row._tr.tc_lst:
        yield _Cell(node, row.table)


def list_blocks(doc):
    blocks = []
    paragraph_index = table_index = 0
    for part in doc.iter_inner_content():
        if isinstance(part, Table):
            rows = []
            for r, row in enumerate(part.rows):
                rows.append([
                    {"cell": {"table": table_index, "row": r, "column": c}, "text": cell.text,
                     **({"read_only": True, "merged_continuation": True} if cell._tc.vMerge == "continue" else {})}
                    for c, cell in enumerate(_cells(row))
                ])
            blocks.append({"type": "table", "table_index": table_index,
                           "style": part.style.name if part.style else None, "rows": rows})
            table_index += 1
        else:
            pictures = part._p.xpath("./w:r/w:drawing | ./w:hyperlink/w:r/w:drawing")
            if part.text.strip() or pictures:
                blocks.append({"type": "paragraph", "index": paragraph_index,
                               "style": part.style.name, "text": part.text})
                if pictures:
                    blocks[-1]["drawings"] = len(pictures)
            # Empty paragraphs still count towards the legacy Word paragraph index.
            paragraph_index += 1
    return blocks


def resolve_target(paragraphs, tables, item):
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
        cell = list(_cells(row))[address.column]
        if cell._tc.vMerge == "continue":
            raise ValueError("Choose the top cell of a vertical merge.")
        return cell.paragraphs
    except IndexError:
        raise ValueError("Cell address is out of range.") from None


def apply_comments(doc, comments, author):
    paragraphs, tables = doc.paragraphs, doc.tables
    rejected = []
    for position, item in enumerate(comments):
        try:
            if not item.comment.strip():
                raise ValueError("Comment text is empty.")
            target = resolve_target(paragraphs, tables, item)
            runs = [run for paragraph in target for run in paragraph.runs if run.text.strip()]
            if not runs:
                raise ValueError("Target has no commentable text.")
            doc.add_comment(runs=runs, text=item.comment, author=author)
        except ValueError as exc:
            rejected.append({"position": position, "reason": str(exc)})
    return {"applied": len(comments) - len(rejected), "rejected": rejected}
