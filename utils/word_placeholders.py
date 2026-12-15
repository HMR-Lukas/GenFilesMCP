"""Fill literal DOCX fields without evaluating expressions or rebuilding the package."""

from copy import deepcopy
from io import BytesIO
import re
from zipfile import ZipFile

from docx.opc.oxml import serialize_part_xml
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

from utils.file_limits import MAX_EXPANDED, check_office

FIELD = re.compile(r"{{\s*([\w.-]{1,120})\s*}}")
STORY = re.compile(r"word/(document|header\d*|footer\d*)\.xml")


def _paragraph(p):
    nodes = [n for n in p.iter(qn("w:t")) if next(n.iterancestors(qn("w:p")), None) is p]
    return nodes, "".join(n.text or "" for n in nodes)


def _fields(root):
    return {match[1] for p in root.iter(qn("w:p")) for match in FIELD.finditer(_paragraph(p)[1])}


def _fill(p, fields, budget):
    nodes, text = _paragraph(p)
    matches = list(FIELD.finditer(text))
    if not matches:
        return
    if len(matches) > 500 or len(nodes) > 5000:
        raise ValueError("Paragraph exceeds template complexity limits.")
    for match in reversed(matches):
        name = match[1]
        if name not in fields:
            raise ValueError(f"Missing field {name}. Check the table row or values.")
        value = fields[name]
        if any(c in value for c in "\r\n\t"):
            raise ValueError("Template values must be single-line text.")
        budget[0] -= len(value.encode("utf-8"))
        if budget[0] < 0:
            raise ValueError("Filled template exceeds expansion limit.")
        offset = 0
        for node in nodes:
            original = node.text or ""
            end = offset + len(original)
            if offset < match.end() and end > match.start():
                node.text = original[:max(0, match.start()-offset)] + value + original[match.end()-offset:]
                node.set(qn("xml:space"), "preserve")
                value = ""
            offset = end
            if end >= match.end():
                break


def _table(records):
    # For a standalone {{items}} paragraph, use the first record's keys as headers.
    columns = list(records[0])
    if not 1 <= len(columns) <= 63 or any(row.keys() != records[0].keys() for row in records):
        raise ValueError("Supply the same 1 to 63 columns for all records.")
    table = OxmlElement("w:tbl")
    props = OxmlElement("w:tblPr")
    props.append(OxmlElement("w:tblW", attrs={qn("w:w"): "5000", qn("w:type"): "pct"}))
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        borders.append(OxmlElement("w:" + side, attrs={qn("w:val"): "single", qn("w:sz"): "4",
                                                      qn("w:color"): "CAD4DC"}))
    props.append(borders)
    table.append(props)
    grid = OxmlElement("w:tblGrid")
    for _ in columns:
        grid.add_gridCol()
    table.append(grid)
    for index, row in enumerate([dict(zip(columns, columns)), *records]):
        tr = table.add_tr()
        tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if index == 0:
            tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for key in columns:
            run = tr.add_tc().p_lst[0].add_r()
            run.text = row[key]
            if not index:
                run.get_or_add_rPr().append(OxmlElement("w:b"))
    return table


def _populate(root, values, groups, used, budget):
    originals = list(root.iter(qn("w:p")))
    replaced = set()
    for tr in list(root.iter(qn("w:tr"))):
        names = _fields(tr)
        selected = {k for k in groups if any(name.startswith(k + ".") for name in names)}
        if not selected:
            continue
        if len(selected) != 1 or any(next(tr.iter(qn("w:" + k)), None) is not None
                                    for k in ("tbl", "gridSpan", "vMerge", "tblHeader", "drawing", "pict", "bookmarkStart",
                                              "commentRangeStart", "sdt", "fldChar", "ins", "del")):
            raise ValueError("Use one record group in a simple, unmerged data row.")
        key = selected.pop()
        used.add(key)
        records = groups[key]
        budget[0] -= len(serialize_part_xml(tr)) * len(records)
        if budget[0] < 0:
            raise ValueError("Repeated rows exceed the expansion limit.")
        replaced.update(tr.iter(qn("w:p")))
        for record in records:
            clone = deepcopy(tr)
            fields = {**values, **{key + "." + k: v for k, v in record.items()}}
            for p in clone.iter(qn("w:p")):
                for attr in list(p.attrib):
                    if attr.rsplit("}", 1)[-1] in ("paraId", "textId"):
                        del p.attrib[attr]
                _fill(p, fields, budget)
            tr.addprevious(clone)
        tr.getparent().remove(tr)
    for p in originals:
        if p in replaced:
            continue
        match = FIELD.fullmatch(_paragraph(p)[1].strip())
        if match and match[1] in groups:
            key = match[1]
            if p.getparent().tag != qn("w:body") or p.xpath(".//w:sectPr | .//w:drawing | .//w:fldChar"):
                raise ValueError("Place the table placeholder in its own plain body paragraph.")
            if key in used:
                raise ValueError("Use a standalone table placeholder only once.")
            used.add(key)
            p.getparent().replace(p, _table(groups[key]))
        else:
            _fill(p, values, budget)


def fill_template(source, values, groups, inspect_only=False):
    check_office(source, "docx")
    with ZipFile(source) as archive:
        roots = {n: parse_xml(archive.read(n)) for n in archive.namelist() if STORY.fullmatch(n)}
        names = {name: _fields(root) for name, root in roots.items()}
        roots = {name: root for name, root in roots.items() if names[name]}
        fields = set().union(*names.values())
        if inspect_only:
            return sorted(fields)
        if not fields:
            raise ValueError("This template has no {{fields}}. Use it as a design reference instead.")
        if set(values) - fields or any(k in groups or k.partition(".")[0] in groups for k in values):
            raise ValueError("Unexpected or ambiguous values. Inspect template fields first.")
        if sum(len(r) for rows in groups.values() for r in rows) > 20000:
            raise ValueError("Too many template cells.")
        for group, records in groups.items():
            required = {key[len(group)+1:] for key in fields if key.startswith(group + ".")}
            if not records or any(required and set(r) != required for r in records):
                raise ValueError(f"Provide rows for {group} with all required fields: {sorted(required)}.")
        used, budget = set(), [MAX_EXPANDED // 2]
        for root in roots.values():
            _populate(root, values, groups, used, budget)
        if used != set(groups):
            raise ValueError("Unused record group. Check the template row placeholders.")
        result = BytesIO()
        with ZipFile(result, "w") as out:
            for entry in archive.infolist():
                name = entry.filename
                out.writestr(entry, serialize_part_xml(roots[name]) if name in roots else archive.read(name))
    result.seek(0)
    check_office(result, "docx")
    return result
