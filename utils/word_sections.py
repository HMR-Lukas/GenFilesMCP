"""Native page sections and WordArt text watermarks in Word header parts."""
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from utils.word_design import PageSection
from utils.word_layout import configure_page

VML = "urn:schemas-microsoft-com:vml"
OFFICE = "urn:schemas-microsoft-com:office:office"


def start_section(doc, item, columns):
    settings = PageSection.model_validate({k: v for k, v in item.items() if k not in ("type", "index_element")})
    section = doc.add_section(WD_SECTION_START.NEW_PAGE)
    section.different_first_page_header_footer = False
    for node in section._sectPr.xpath("./w:pgNumType"):
        node.attrib.pop(qn("w:start"), None)
    if settings.columns:
        columns = settings.columns
        cols = section._sectPr.find(qn("w:cols"))
        if cols is None:
            cols = OxmlElement("w:cols")
            section._sectPr.insert_element_before(cols, "w:docGrid")
        cols.clear()
        cols.set(qn("w:num"), str(columns))
        cols.set(qn("w:space"), "720")
    configure_page(section, settings, columns)
    return columns


def add_watermark(doc, spec, separate_cover=False):
    """Write one floating text shape per active header, leaving linked headers shared."""
    seen = set()
    for i, section in enumerate(doc.sections):
        if i == 0 and separate_cover and not spec.include_cover:
            continue
        bands = [section.header]
        if section.different_first_page_header_footer:
            bands.append(section.first_page_header)
        if doc.settings.odd_and_even_pages_header_footer:
            bands.append(section.even_page_header)
        for band in bands:
            if band.part.partname in seen:
                continue
            seen.add(band.part.partname)
            paragraph = band.paragraphs[0] if band.paragraphs else band.add_paragraph()
            pict = OxmlElement("w:pict")
            paragraph.add_run()._r.append(pict)
            shape_id = f"PowerPlusWaterMarkObject{len(seen)}"
            width = min(section.page_width.pt * 0.73, 480)
            height = min(90, width * 1.4 / max(4, len(spec.text)))
            style = (f"position:absolute;width:{width:.1f}pt;height:{height:.1f}pt;"
                     f"rotation:{315 if spec.diagonal else 0};z-index:-251654144;"
                     "mso-position-horizontal:center;mso-position-horizontal-relative:page;"
                     "mso-position-vertical:center;mso-position-vertical-relative:page")
            preset = etree.SubElement(pict, f"{{{VML}}}shapetype", nsmap={"v": VML, "o": OFFICE},
                                      id="_x0000_t136", coordsize="21600,21600",
                                      path="m@7,l@8,m@5,21600l@6,21600e", adj="10800")
            preset.set(f"{{{OFFICE}}}spt", "136")
            formulas = etree.SubElement(preset, f"{{{VML}}}formulas")
            for eqn in ("sum #0 0 10800", "prod #0 2 1", "sum 21600 0 @1",
                        "sum 0 0 @2", "sum 21600 0 @3", "if @0 @3 0",
                        "if @0 21600 @1", "if @0 0 @2", "if @0 @4 21600"):
                etree.SubElement(formulas, f"{{{VML}}}f", eqn=eqn)
            etree.SubElement(preset, f"{{{VML}}}path", textpathok="t")
            etree.SubElement(preset, f"{{{VML}}}textpath", on="t", fitshape="t")
            shape = etree.SubElement(pict, f"{{{VML}}}shape", nsmap={"v": VML, "o": OFFICE},
                                     id=shape_id, style=style, type="#_x0000_t136",
                                     fillcolor="#" + spec.color.lstrip("#"),
                                     stroked="f")
            shape.set(f"{{{OFFICE}}}spid", f"_x0000_s{2048+len(seen)}")
            shape.set(f"{{{OFFICE}}}spt", "136")
            shape.set(f"{{{OFFICE}}}allowincell", "f")
            etree.SubElement(shape, f"{{{VML}}}path", textpathok="t")
            etree.SubElement(shape, f"{{{VML}}}textpath", on="t", fitshape="t",
                             style='font-family:"Arial";font-size:1pt;font-weight:bold', string=spec.text)
