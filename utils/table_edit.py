"""Single structural edits on native Word tables, addressed using visible cells."""

from copy import deepcopy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Twips
from docx.table import _Cell


def _new_cell(reference, text):
    # Copy formatting only. Never duplicate embedded objects, bookmark IDs or comments.
    node = OxmlElement("w:tc")
    if reference.tcPr is not None:
        node.append(deepcopy(reference.tcPr))
    node.grid_span = 1
    paragraph = node.add_p()
    for props in reference.xpath("./w:p[1]/w:pPr"):
        paragraph.append(deepcopy(props))
    if text:
        run = paragraph.add_r()
        for props in reference.xpath("./w:p[1]/w:r[1]/w:rPr"):
            run.append(deepcopy(props))
        run.text = text
    return node


def _check_removal(nodes):
    for node in nodes:
        if node.xpath(".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference | "
                      ".//w:bookmarkStart | .//w:bookmarkEnd | .//w:fldChar | .//w:sdt | "
                      ".//w:drawing | .//w:object | .//w:pict | .//w:tbl | .//w:ins | .//w:del"):
            raise ValueError("This selection includes protected objects or annotations. Edit it in Word.")


def _values(op, count):
    if op.values is None:
        return [""] * count
    if len(op.values) != count:
        raise ValueError(f"Supply exactly {count} values.")
    return [v.replace("\r\n", "\n").replace("\r", "\n") for v in op.values]


def _resize(grid, rows, weights, total):
    widths = [round(total * weight / sum(weights)) for weight in weights]
    widths[-1] += total - sum(widths)
    if min(widths) < 1:
        raise ValueError("Column widths are too small.")
    for col, width in zip(grid.gridCol_lst, widths, strict=True):
        col.w = Twips(width)
    for row in rows:
        for cell, width in zip(row.tc_lst, widths, strict=True):
            cell.width = Twips(width)


def apply_table_edit(tables, op):
    if op.table >= len(tables):
        raise ValueError("Table index out of range.")
    table = tables[op.table]
    rows = table._tbl.tr_lst
    grid = table._tbl.tblGrid
    n, m = len(rows), len(grid.gridCol_lst)
    if not n or not m or n*m > 20000:
        raise ValueError("Unsupported table size.")
    if op.action == "repair_page_breaks":
        for row in rows:
            props = row.get_or_add_trPr()
            for old in props.findall(qn("w:cantSplit")):
                props.remove(old)
            props.insert_element_before(OxmlElement("w:cantSplit"), "w:trHeight", "w:tblHeader", "w:jc")
        return
    if op.action == "split_cell" and op.row < n and op.column < len(rows[op.row].tc_lst):
        cell = rows[op.row].tc_lst[op.column]
        if cell.vMerge is not None:
            if cell.vMerge != "restart" or cell.grid_span != 1 or any(len(row.tc_lst) != m for row in rows):
                raise ValueError("Choose the top cell of a simple vertical merge.")
            cell.vMerge = None
            for row in rows[op.row+1:]:
                following = row.tc_lst[op.column]
                if following.vMerge != "continue":
                    break
                following.vMerge = None
            return
    if table._tbl.xpath("./w:tr/w:trPr/w:gridBefore | "
                        "./w:tr/w:trPr/w:gridAfter | .//w:hMerge | ./w:sdt | ./w:tr/w:sdt"):
        raise ValueError("Structural edits require a regular grid without vertical merges or skipped cells.")
    if table._tbl.xpath("./w:tr/w:tc/w:tcPr/w:vMerge") and op.action != "merge_cells":
        raise ValueError("Split existing vertical merges before changing the grid.")
    if any(sum(c.grid_span for c in row.tc_lst) != m for row in rows):
        raise ValueError("Inconsistent table grid.")
    r, c = op.row, op.column
    if r is not None and r >= n + int(op.action == "insert_row"):
        raise ValueError("Row index out of range.")
    if op.action in ("merge_cells", "split_cell"):
        cells = rows[r].tc_lst
        if c >= len(cells):
            raise ValueError("Visible column out of range.")
        cell = cells[c]
        if op.action == "merge_cells":
            if op.end_row is not None:
                if not r < op.end_row < n or any(len(row.tc_lst) != m for row in rows):
                    raise ValueError("Vertical merging requires a regular grid and a later end_row.")
                targets = [row.tc_lst[c] for row in rows[r:op.end_row+1]]
                if any(row.xpath("./w:trPr/w:tblHeader") for row in rows[r:op.end_row+1]):
                    raise ValueError("Do not merge across a repeated header.")
            elif not c < op.end_column < len(cells):
                raise ValueError("Merge at least two adjacent cells in the same row.")
            else:
                targets = cells[c:op.end_column + 1]
            if any(t.vMerge is not None for t in targets):
                raise ValueError("Overlapping merge. Split the existing range first.")
            _check_removal(targets)
            _Cell(cell, table).merge(_Cell(targets[-1], table))
        else:
            span = cell.grid_span
            if span < 2:
                raise ValueError("Select a horizontally merged cell.")
            start = sum(t.grid_span for t in cells[:c])
            cell.grid_span = 1
            previous = cell
            for i in range(span):
                target = cell if i == 0 else _new_cell(cell, "")
                if i:
                    previous.addnext(target)
                target.width = grid.gridCol_lst[start+i].w
                previous = target
        return

    if op.action == "delete_row":
        if n == 1:
            raise ValueError("Cannot remove the last row.")
        _check_removal([rows[r]])
        table._tbl.remove(rows[r])
        return
    if op.action == "insert_row":
        if (n+1)*m > 20000:
            raise ValueError("Too many cells.")
        reference = rows[min(r, n-1)]
        if len(reference.tc_lst) != m:
            raise ValueError("Insert next to a row without merged cells.")
        row = OxmlElement("w:tr")
        props = row.get_or_add_trPr()
        props.append(OxmlElement("w:cantSplit"))
        for original, text in zip(reference.tc_lst, _values(op, m)):
            row.append(_new_cell(original, text))
        if r == n:
            rows[-1].addnext(row)
        else:
            rows[r].addprevious(row)
        return

    if c >= m + int(op.action == "insert_column"):
        raise ValueError("Column index out of range.")
    if any(len(row.tc_lst) != m for row in rows):
        raise ValueError("Split merged cells before changing columns.")
    weights = [col.w.twips if col.w else 0 for col in grid.gridCol_lst]
    if min(weights) < 1:
        raise ValueError("Column changes require explicit grid widths.")
    total = sum(weights)
    if op.action == "insert_column":
        if m >= 63 or (m+1)*n > 20000:
            raise ValueError("Too many columns or cells.")
        ref = min(c, m-1)
        weights.insert(c, weights[ref])
        grid.insert(c, OxmlElement("w:gridCol"))
        for row, text in zip(rows, _values(op, n)):
            original = row.tc_lst[ref]
            target = _new_cell(original, text)
            if c == m:
                original.addnext(target)
            else:
                original.addprevious(target)
    else:
        if m == 1:
            raise ValueError("Cannot remove the last column.")
        _check_removal([row.tc_lst[c] for row in rows])
        weights.pop(c)
        grid.remove(grid.gridCol_lst[c])
        for row in rows:
            row.remove(row.tc_lst[c])
    _resize(grid, rows, weights, total)
