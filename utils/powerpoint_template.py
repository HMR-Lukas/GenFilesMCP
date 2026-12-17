"""Use the masters and layouts from a PPTX or POTX without its sample slides."""
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.util import Pt

from utils.file_limits import check_office


def _xml(data):
    root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("Unsupported template XML.")
    return root


def _clean_part(name, data):
    if name == "[Content_Types].xml":
        root = _xml(data)
        main = root.find("./*[@PartName='/ppt/presentation.xml']")
        if main is None or main.get("ContentType") not in (CT.PML_TEMPLATE_MAIN, CT.PML_PRESENTATION_MAIN):
            raise ValueError("Use a macro-free PPTX or POTX template.")
        main.set("ContentType", CT.PML_PRESENTATION_MAIN)
    elif name == "ppt/presentation.xml":
        root = _xml(data)
        for node in list(root):
            if etree.QName(node).localname in {"sldIdLst", "custShowLst", "extLst", "photoAlbum"}:
                root.remove(node)
    elif name.endswith(".rels"):
        root = _xml(data)
        for rel in list(root):
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if name == "_rels/.rels" and kind != "officeDocument":
                root.remove(rel)
            elif name == "ppt/_rels/presentation.xml.rels" and kind in {
                "slide", "commentAuthors", "authors", "customXml", "tags", "presProps", "viewProps"
            }:
                root.remove(rel)
            elif rel.get("TargetMode") == "External":
                if kind != "hyperlink" or not rel.get("Target", "").lower().startswith(("https://", "mailto:")):
                    raise ValueError("Use a template without linked media, data or unsafe external links.")
            elif kind in {"oleObject", "control", "vbaProject"}:
                raise ValueError("Embedded controls, OLE objects and macros are unsupported.")
    else:
        return data
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True)


def open_template(data):
    source = BytesIO(data)
    check_office(source, "pptx")
    normalized = BytesIO()
    try:
        with ZipFile(source) as original, ZipFile(normalized, "w", ZIP_DEFLATED) as output:
            for name in original.namelist():
                if name.startswith(("ppt/slides/", "ppt/notesSlides/", "ppt/comments/", "docProps/")):
                    continue
                output.writestr(name, _clean_part(name, original.read(name)))
        deck = Presentation(normalized)
        if not deck.slide_width or not deck.slide_height or not any(m.slide_layouts for m in deck.slide_masters):
            raise ValueError("Template requires a slide master with layouts and a page size.")
        if len(deck.slides):
            raise ValueError("Cannot separate sample slides from this template.")
        return deck
    except ValueError:
        raise
    except Exception:
        raise ValueError("Cannot read this template. Use a valid PPTX or POTX file.") from None


TITLES = {PH.TITLE, PH.CENTER_TITLE}
BODIES = {PH.BODY, PH.OBJECT}


def _choose(deck, spec, cover):
    layouts = [item for master in deck.slide_masters for item in master.slide_layouts]
    if spec.layout_name:
        matches = [item for item in layouts if item.name == spec.layout_name]
        if not matches:
            raise ValueError("Unknown layout_name. Use inspect_powerpoint_template first.")
        return matches[0]

    def score(item):
        types = [p.placeholder_format.type for p in item.placeholders]
        count = sum(t in BODIES for t in types)
        title = any(t in TITLES for t in types)
        if cover:
            return (PH.SUBTITLE in types, PH.CENTER_TITLE in types, title, -count)
        return (title, count == 1, PH.SUBTITLE not in types, -count)

    return max(layouts, key=score)


def template_slide(deck, spec, cover, style):
    """Keep inherited formatting and fit generated content to the selected placeholder."""
    slide = deck.slides.add_slide(_choose(deck, spec, cover))
    width, height = deck.slide_width, deck.slide_height

    def find(types):
        return next((p for p in slide.placeholders if p.placeholder_format.type in types), None)

    def write(shape, text, top, size, title=False):
        fallback = shape is None
        if fallback:
            shape = slide.shapes.add_textbox(width // 20, int(height * top), width * 9 // 10, height // 5)
            shape.text_frame.word_wrap = True
        shape.text = text
        for p in shape.text_frame.paragraphs:
            if fallback:
                p.font.size = Pt(size)
            if style.font_name:
                p.font.name = style.font_name
            color = style.accent_color if title and style.accent_color else style.text_color
            if color:
                p.font.color.rgb = RGBColor.from_string(color.upper())
        return shape

    write(find(TITLES), spec.title, 0.30 if cover else 0.04, 30, True)
    if spec.subtitle:
        write(find({PH.SUBTITLE}), spec.subtitle, 0.55, 20)
    bodies = [p for p in slide.placeholders if p.placeholder_format.type in BODIES]
    body = bodies[0] if bodies else None
    media = find({PH.PICTURE}) if spec.image else None
    if spec.table:
        media = find({PH.TABLE})
    if spec.chart:
        media = find({PH.CHART})
    if spec.image and spec.bullets and media is None and len(bodies) > 1:
        media = bodies[1]
    bounds = (width // 20, height // 4, width * 9 // 10, height * 2 // 3)
    if body is not None and all(v is not None for v in (body.left, body.top, body.width, body.height)):
        bounds = body.left, body.top, body.width, body.height
    x, y, w, h = bounds
    if spec.bullets:
        if body is None:
            body = slide.shapes.add_textbox(*bounds)
            body.text_frame.word_wrap = True
            media = None
        write(body, "\n".join(spec.bullets), 0.25, 20)
        if spec.image and media is None:
            body.width = w * 48 // 100
            bounds = x + w * 52 // 100, y, w * 48 // 100, h
    if media is not None and all(v is not None for v in (media.left, media.top, media.width, media.height)):
        bounds = media.left, media.top, media.width, media.height
    # Unused placeholders otherwise show editing prompts over charts and images.
    for placeholder in list(slide.placeholders):
        if not placeholder.text:
            slide.shapes._spTree.remove(placeholder._element)
    return slide, bounds
