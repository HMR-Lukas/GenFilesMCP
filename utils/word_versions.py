"""DOCX version fingerprints, change summaries and post-save content checks."""

from difflib import SequenceMatcher
from hashlib import sha256
from itertools import zip_longest
from zipfile import ZipFile

from docx import Document
from docx.table import _Cell
from lxml import etree

from utils.word_revisions import proposed_view


def version(stream):
    return sha256(stream.getbuffer()).hexdigest()


def _signature(node):
    return sha256(etree.tostring(node, method="c14n", exclusive=True)).digest()


def _snapshot(stream):
    doc = Document(stream)
    proposed_view(doc.element)
    paragraphs = [(p.text, _signature(p._p)) for p in doc.paragraphs]
    tables = []
    layouts = []
    for table in doc.tables:
        tables.append([[(_Cell(c, table).text, _signature(c)) for c in row.tc_lst]
                       for row in table._tbl.tr_lst])
        layouts.append(_signature(table._tbl))
    return paragraphs, tables, layouts, str(doc.part.partname).lstrip("/")


def _pairs(old, new):
    # Align unchanged text around insertions so subsequent indices stay meaningful.
    if len(old) == len(new):
        yield from zip(range(len(old)), range(len(new)))
        return
    for _, i, stop, j, end in SequenceMatcher(None, old, new).get_opcodes():
        yield from zip_longest(range(i, stop), range(j, end))


def _changes(before, after):
    def compare(a, b, address):
        for i, j in _pairs([x[0] for x in a], [x[0] for x in b]):
            left = a[i] if i is not None else None
            right = b[j] if j is not None else None
            if left == right:
                continue
            kind = "insert" if left is None else "delete" if right is None else (
                "format_or_markup" if left[0] == right[0] else "replace")
            yield {**address(i, j), "change": kind,
                   "before": left[0][:500] if left else None, "after": right[0][:500] if right else None,
                   "text_truncated": any(x and len(x[0]) > 500 for x in (left, right))}

    yield from compare(before[0], after[0], lambda i, j: {"index": i, "new_index": j})
    for t, (a, b) in enumerate(zip_longest(before[1], after[1], fillvalue=[])):
        def keys(rows):
            return [tuple(x[0] for x in row) for row in rows]
        changed = False
        for r, s in _pairs(keys(a), keys(b)):
            left, right = a[r] if r is not None else [], b[s] if s is not None else []
            for item in compare(left, right, lambda i, j: {
                    "table": t, "row": r, "new_row": s, "column": i, "new_column": j}):
                changed = True
                yield item
        if not changed and (t >= min(len(before[2]), len(after[2])) or before[2][t] != after[2][t]):
            yield {"table": t, "change": "table_layout"}


def _verify_structure(a, b, op):
    expected = [[v[0] for v in row] for row in a]
    r, c = op.row, op.column
    values = [v.replace("\r\n", "\n").replace("\r", "\n") for v in op.values or []]
    if op.action == "insert_row":
        expected.insert(r, values or [""] * len(expected[0]))
    elif op.action == "delete_row":
        expected.pop(r)
    elif op.action == "insert_column":
        for i, row in enumerate(expected):
            row.insert(c, values[i] if values else "")
    elif op.action == "delete_column":
        for row in expected:
            row.pop(c)
    elif op.action == "merge_cells" and op.end_row is not None:
        cells = expected[r:op.end_row+1]
        cells[0][c] = "\n".join(row[c] for row in cells if row[c])
        for row in cells[1:]:
            row[c] = ""
    elif op.action == "merge_cells":
        selection = slice(c, op.end_column+1)
        expected[r][selection] = ["\n".join(filter(None, expected[r][selection]))]
    elif op.action == "split_cell":
        expected[r][c+1:c+1] = [""] * (len(b[r]) - len(a[r]))
    if expected != [[v[0] for v in row] for row in b]:
        raise ValueError("Table verification failed. Unexpected cell content or row order.")


def _verify(before, after, edits, op):
    """Independently reconstruct the expected text and protect untargeted cells."""
    if len(before[1]) != len(after[1]):
        raise ValueError("Unexpected change to the number of tables.")
    protected = 0
    targets = {}
    for edit in edits:
        key = None if edit.cell is None else (edit.cell.table, edit.cell.row, edit.cell.column)
        targets.setdefault((key, edit.index), []).append(edit)

    def verify_text(original, procedures):
        text = original
        leading, trailing = [], []
        for edit in procedures:
            if edit.action == "replace":
                text = text.replace(edit.find, edit.text, 1) if edit.find else edit.text
            elif edit.action == "insert_before":
                leading.append(edit.text)
            elif edit.action == "insert_after":
                trailing.append(edit.text)
        return [v.replace("\r\n", "\n").replace("\r", "\n") for v in [*leading, text, *trailing]]

    expected = []
    for i, (text, sig) in enumerate(before[0]):
        edits_here = targets.get((None, i), [])
        if not edits_here and (len(after[0]) <= len(expected) or after[0][len(expected)][1] != sig):
            raise ValueError("An untargeted paragraph changed.")
        expected.extend(verify_text(text, edits_here))
    expected.extend(e.text.replace("\r\n", "\n").replace("\r", "\n") for e in targets.get((None, None), []))
    if expected != [v[0] for v in after[0]]:
        raise ValueError("Paragraph verification failed. Unexpected text or order.")

    for t, (a, b) in enumerate(zip(before[1], after[1])):
        if op and op.table == t:
            _verify_structure(a, b, op)
            continue
        if [len(row) for row in a] != [len(row) for row in b]:
            raise ValueError("Unexpected change to table dimensions.")
        for r, row in enumerate(a):
            for c, old in enumerate(row):
                actions = targets.get(((t, r, c), None), [])
                if not actions:
                    if b[r][c] != old:
                        raise ValueError("An untargeted cell changed.")
                    protected += 1
                elif b[r][c][0] != "\n".join(verify_text(old[0], actions)):
                    raise ValueError("The edited cell differs from the intended text.")
    return protected


def compare_versions(source, result, *, edits=None, table_edit=None, tracked=False):
    before, after = _snapshot(source), _snapshot(result)
    with ZipFile(source) as a, ZipFile(result) as b:
        names = set(a.namelist()) | set(b.namelist())
        main = before[3]
        parts = sorted(n for n in names if n != main and (
            n not in a.NameToInfo or n not in b.NameToInfo or a.read(n) != b.read(n)))
        main_changed = main not in b.NameToInfo or a.read(main) != b.read(main)
    report = {"source_version": version(source), "result_version": version(result),
              "changed_parts": parts[:40], "changed_parts_count": len(parts),
              "main_xml_changed": main_changed, "changes": [], "change_count": 0}
    formats = []
    if edits is not None:
        if parts and not (tracked and parts == ["word/settings.xml"]):
            raise ValueError("Unexpected change to a document part outside the body.")
        report["unchanged_cells_checked"] = _verify(before, after, edits, table_edit)
        report["verified"] = True
        if table_edit:
            t = table_edit.table
            report["table_edit"] = {
                **table_edit.model_dump(exclude={"values"}, exclude_none=True),
                "rows_before": len(before[1][t]), "rows_after": len(after[1][t]),
                "cells_before": sum(map(len, before[1][t])), "cells_after": sum(map(len, after[1][t])),
            }
        formats = [e.model_dump(exclude_none=True) for e in edits if e.action == "format"]
        if formats:
            report["requested_formats"] = formats[:60]
    for change in _changes(before, after):
        report["change_count"] += 1
        if len(report["changes"]) < 60:
            report["changes"].append(change)
    report["truncated"] = (report["change_count"] > len(report["changes"]) or len(parts) > 40
                           or len(formats) > 60)
    source.seek(0)
    result.seek(0)
    return report
