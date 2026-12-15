"""Apply targeted edits to a DOCX copy without rebuilding the document."""

from copy import deepcopy
from difflib import SequenceMatcher
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.opc.oxml import serialize_part_xml
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from utils.word_table import apply_cell_layout
from utils.word_revisions import Revisions
from utils.table_edit import apply_table_edit
from utils.word_review import resolve_target
from utils.word_layout import apply_format, set_cell_fill


def _replace(paragraph, find, text):
    """Edit only text nodes. Retain drawings, comments, hyperlinks and run styles."""
    xml = paragraph._p
    if xml.xpath(".//w:fldChar | .//w:fldSimple | .//w:ins | .//w:del | .//w:sdt | .//m:oMath"):
        raise ValueError("This paragraph contains fields, tracked revisions, equations or content controls.")
    nodes = xml.xpath("./w:r/w:t | ./w:hyperlink/w:r/w:t")
    original = paragraph.text
    if "".join(node.text or "" for node in nodes) != original:
        raise ValueError("This paragraph contains non-text separators. Choose a plain text paragraph.")
    if any(c in text for c in "\n\r\t"):
        raise ValueError("Use plain text for replacements and insert_after for new paragraphs.")
    if not original:
        if xml.xpath(".//w:drawing | .//w:pict | .//w:object"):
            raise ValueError("This paragraph contains only an object. Insert a new paragraph instead.")
        paragraph.add_run(text)
        return

    start = original.index(find) if find else 0
    old = find or original
    # Work backwards so offsets of earlier text stay valid across formatted runs.
    spans = []
    offset = 0
    for node in nodes:
        end = offset + len(node.text or "")
        if end > offset:
            spans.append((offset, end, node))
        offset = end
    for operation, a, b, c, d in reversed(SequenceMatcher(None, old, text).get_opcodes()):
        if operation == "equal":
            continue
        left, right = start + a, start + b
        replacement = text[c:d]
        for lo, hi, node in spans:
            if left == right:
                # Insertions inherit the style inside the selected text.
                anchor = left - 1 if a else left
                if not lo <= anchor < hi:
                    continue
            elif hi <= left or lo >= right:
                continue
            value = node.text or ""
            node.text = value[:max(0, left - lo)] + replacement + value[min(hi, right) - lo:]
            node.set(qn("xml:space"), "preserve")
            replacement = ""


def _insert(anchor, text, after):
    node = OxmlElement("w:p")
    if after:
        anchor._p.addnext(node)
    else:
        anchor._p.addprevious(node)
    paragraph = Paragraph(node, anchor._parent)
    # Keep body/list formatting without duplicating section breaks or headings.
    if anchor.style.name.startswith(("Heading", "Title", "Subtitle")):
        paragraph.add_run(text)
        return paragraph
    if anchor._p.pPr is not None:
        props = deepcopy(anchor._p.pPr)
        for child in props.xpath("./w:sectPr | ./w:pageBreakBefore"):
            props.remove(child)
        node.append(props)
    run = paragraph.add_run(text)
    if anchor.runs and anchor.runs[0]._r.rPr is not None:
        run._r.insert(0, deepcopy(anchor.runs[0]._r.rPr))
    return paragraph


def edit_document(source, edits, table_edit=None, revision_author=None):
    doc = Document(source)
    tracking = Revisions(doc, revision_author) if revision_author else None
    if tracking and (table_edit or any(edit.action == "format" for edit in edits)):
        raise ValueError("Tracking supports only text replacements and insertions.")
    paragraphs, tables = doc.paragraphs, doc.tables
    if table_edit:
        apply_table_edit(tables, table_edit)
    after, targets = {}, {}
    for position, edit in enumerate(edits):
        try:
            if edit.action == "append":
                inserted = doc.add_paragraph(edit.text)
                if tracking:
                    tracking.insertions.append(inserted)
                continue
            address = (edit.index, None if edit.cell is None else
                       (edit.cell.table, edit.cell.row, edit.cell.column))
            if address not in targets:
                targets[address] = resolve_target(paragraphs, tables, edit)
            target = targets[address]
            if edit.action == "format":
                if edit.cell_layout:
                    apply_cell_layout(target[0]._parent, edit.cell_layout)
                if edit.fill:
                    set_cell_fill(target[0]._parent, edit.fill)
                if edit.format:
                    for paragraph in target:
                        apply_format(paragraph, edit.format.model_dump(exclude_none=True))
            elif edit.action == "replace":
                if edit.find:
                    matches = [p for p in target if edit.find in p.text]
                    if not matches:
                        raise ValueError("Text not found. Check the original spelling and target.")
                    if len(matches) != 1 or matches[0].text.find(edit.find) != matches[0].text.rfind(edit.find):
                        raise ValueError("Text occurs more than once. Provide a longer unique find value.")
                    target = matches
                if len(target) != 1:
                    raise ValueError("This cell has multiple paragraphs. Supply a unique find value.")
                if tracking:
                    tracking.capture(target[0])
                _replace(target[0], edit.find, edit.text)
            elif edit.action == "insert_before":
                inserted = _insert(target[0], edit.text, False)
                if tracking:
                    tracking.insertions.append(inserted)
            else:
                key = target[-1]._p
                after[key] = _insert(after.get(key, target[-1]), edit.text, True)
                if tracking:
                    tracking.insertions.append(after[key])
        except ValueError as exc:
            raise ValueError(f"edits[{position}]: {exc}") from exc

    if tracking:
        tracking.finish(doc)
    # Copy untouched package members byte-for-byte, including styles and media.
    result = BytesIO()
    main = str(doc.part.partname).lstrip("/")
    with ZipFile(source) as original, ZipFile(result, "w") as output:
        for entry in original.infolist():
            data = serialize_part_xml(doc.element) if entry.filename == main else original.read(entry)
            if tracking and entry.filename == "word/settings.xml":
                data = serialize_part_xml(doc.settings.element)
            output.writestr(entry, data)
    result.seek(0)
    return result
