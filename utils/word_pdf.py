"""Compatibility adjustments for LibreOffice's import of Word table styles."""

from io import BytesIO
from zipfile import ZipFile

from docx.opc.oxml import serialize_part_xml
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsmap, qn


def prepare_word_pdf(source: BytesIO) -> BytesIO:
    """Make the Light List column separators explicit in the conversion copy."""
    with ZipFile(source) as archive:
        xml = archive.read("word/document.xml")
        if b"LightList-Accent1" not in xml or "word/styles.xml" not in archive.namelist():
            return source
        styles = parse_xml(archive.read("word/styles.xml"))
        style = styles.find('w:style[@w:styleId="LightList-Accent1"]', nsmap)
        if style is None:
            return source
        # Writer 7.4 only paints vertical separators on alternating rows.
        edge = style.find('w:tblStylePr[@w:type="band1Horz"]/w:tcPr/w:tcBorders/w:right', nsmap)
        if edge is None:
            return source
        root = parse_xml(xml)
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
        if not changed:
            return source
        result = BytesIO()
        with ZipFile(result, "w") as output:
            for entry in archive.infolist():
                data = serialize_part_xml(root) if entry.filename == "word/document.xml" else archive.read(entry)
                output.writestr(entry, data)
        result.seek(0)
        return result
