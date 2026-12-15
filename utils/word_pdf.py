"""Compatibility adjustments for LibreOffice's import of Word table styles."""

from io import BytesIO
from zipfile import ZipFile

from docx.opc.oxml import serialize_part_xml
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsmap, qn
from utils.word_revisions import proposed_view


def _fix_light_list(root, archive):
    styles = parse_xml(archive.read("word/styles.xml"))
    style = styles.find('w:style[@w:styleId="LightList-Accent1"]', nsmap)
    if style is None:
        return False
    # Writer 7.4 only paints vertical separators on alternating rows.
    edge = style.find('w:tblStylePr[@w:type="band1Horz"]/w:tcPr/w:tcBorders/w:right', nsmap)
    if edge is None:
        return False
    changed = False
    for props in root.xpath(".//w:tbl/w:tblPr"):
        ref = props.find(qn("w:tblStyle"))
        if ref is None or ref.get(qn("w:val")) != "LightList-Accent1":
            continue
        look = props.find(qn("w:tblLook"))
        if look is not None and look.get(qn("w:noHBand")) in ("1", "true"):
            continue
        if props.find(qn("w:tblBorders")) is not None:
            continue
        borders = OxmlElement("w:tblBorders")
        borders.append(OxmlElement("w:insideV", attrs=dict(edge.attrib)))
        props.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
        changed = True
    return changed


def _resolve_toc(root):
    # LibreOffice 7.4 leaves fields nested in the cached TOC result empty.
    # Drop only our own outer field so Writer evaluates the PAGEREF fields.
    entries = root.xpath('./w:body/w:p[w:r/w:instrText[contains(., "PAGEREF _GenFiles")]]')
    if not entries:
        return False
    first = entries[0].findall(qn("w:r"))
    last = entries[-1].findall(qn("w:r"))
    if (len(first) < 3 or len(last) < 2 or not first[1].xpath('./w:instrText[starts-with(., " TOC ")]')
            or not first[0].xpath('./w:fldChar[@w:fldCharType="begin"]')
            or not first[2].xpath('./w:fldChar[@w:fldCharType="separate"]')
            or not all(r.xpath('./w:fldChar[@w:fldCharType="end"]') for r in last[-2:])):
        return False
    for run in first[:3] + [last[-1]]:
        run.getparent().remove(run)
    return True


def prepare_word_pdf(source: BytesIO) -> BytesIO:
    """Adjust known Word/Writer differences only in the conversion copy."""
    with ZipFile(source) as archive:
        xml = archive.read("word/document.xml")
        light_list = b"LightList-Accent1" in xml and "word/styles.xml" in archive.namelist()
        if not light_list and not any(tag in xml for tag in (b"PAGEREF _GenFiles", b"<w:ins ", b"<w:del ")):
            return source
        root = parse_xml(xml)
        changed = proposed_view(root)
        changed = _resolve_toc(root) or changed
        if light_list:
            changed = _fix_light_list(root, archive) or changed
        if not changed:
            return source
        result = BytesIO()
        with ZipFile(result, "w") as output:
            for entry in archive.infolist():
                data = serialize_part_xml(root) if entry.filename == "word/document.xml" else archive.read(entry)
                output.writestr(entry, data)
        result.seek(0)
        return result
