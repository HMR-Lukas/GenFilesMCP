"""Use the masters and layouts from a PPTX or POTX without its sample slides."""
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.dml.color import RGBColor
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.util import Pt

from utils.file_limits import check_office
from utils.powerpoint_samples import analyze_samples, decorate, sample_text, visual_frame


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


def open_template(data, *, analyze=True):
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
        if analyze:
            with ZipFile(source) as original:
                analyze_samples(original, deck, _xml)
        return deck
    except ValueError:
        raise
    except Exception:
        raise ValueError("Cannot read this template. Use a valid PPTX or POTX file.") from None


TITLES = {PH.TITLE, PH.CENTER_TITLE}
BODIES = {PH.BODY, PH.OBJECT}


def choose_layout(deck, spec, cover):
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
        if spec.kind == "section":
            return (title and PH.BODY in types and count == 1, title, PH.SUBTITLE in types)
        if spec.kind == "comparison":
            return (title, count == 2, count == 1, -count)
        if spec.image or spec.images:
            pictures = types.count(PH.PICTURE)
            needed = len(spec.images) or 1
            suitable = pictures == needed and (not (spec.bullets or spec.text) or count > 0)
            paired = count == 2 and (spec.bullets or spec.text or needed == 2) and types.count(PH.OBJECT) == 2
            return (title, suitable, pictures == 0, bool(paired), count == 1, PH.OBJECT in types, -count)
        if cover:
            return (PH.SUBTITLE in types, PH.CENTER_TITLE in types, title, -count)
        return (title, count == 1, PH.OBJECT in types, PH.SUBTITLE not in types, -count)

    return max(layouts, key=score)


def template_slide(deck, spec, cover, style, layout, fallbacks, sample=None):
    """Keep inherited formatting and fit generated content to the selected placeholder."""
    slide = deck.slides.add_slide(layout)
    decorate(slide, sample, style, spec)
    frames = sample.frames if sample else {}
    width, height = deck.slide_width, deck.slide_height

    def find(types):
        return next((p for p in slide.placeholders if p.placeholder_format.type in types), None)

    def write(shape, text, top, size, role):
        title = role == "title"
        fallback = shape is None
        if fallback:
            if role not in frames:
                fallbacks.append(role)
            shape = slide.shapes.add_textbox(width // 20, int(height * top), width * 9 // 10, height // 5)
            shape.text_frame.word_wrap = True
        shape.text = text
        for p in shape.text_frame.paragraphs:
            if fallback:
                p.font.size = Pt(size)
            font = style.heading_font if title and style.heading_font else style.font_name
            if font:
                p.font.name = font
            color = style.accent_color if title and style.accent_color else style.text_color
            if color:
                p.font.color.rgb = RGBColor.from_string(color.upper())
        sample_text(shape, role, sample, style, move=role != "body")
        return shape

    write(find(TITLES), spec.title, 0.30 if cover else 0.04, 30, "title")
    if spec.subtitle:
        subtitle = find({PH.SUBTITLE})
        if subtitle is None and spec.kind == "section":
            subtitle = find({PH.BODY})
        write(subtitle, spec.subtitle, 0.55, 20, "subtitle")
    bodies = [p for p in slide.placeholders if p.placeholder_format.type in BODIES]
    body = bodies[0] if bodies else None
    media = find({PH.PICTURE}) if spec.image else None
    if spec.table:
        media = find({PH.TABLE})
    if spec.chart:
        media = find({PH.CHART})
    paired = bool((spec.image or spec.table or spec.chart) and (spec.bullets or spec.text))
    visual = visual_frame(sample, spec, paired)
    if paired and media is None and len(bodies) > 1:
        body, media = sorted(bodies[:2], key=lambda shape: shape.left or 0, reverse=spec.visual_side == "left")

    def usable(shape):
        return (shape is not None and shape.left is not None and shape.top is not None
                and shape.width and shape.height and shape.width > 0 and shape.height > 0)

    pictures = [p for p in slide.placeholders if p.placeholder_format.type == PH.PICTURE and usable(p)]
    if spec.images and len(pictures) == len(spec.images):
        media = pictures[0]
    if not usable(media):
        media = None
    bounds = (width // 20, height // 4, width * 9 // 10, height * 2 // 3)
    if "body" in frames and (not paired or visual) and not spec.images:
        bounds = frames["body"]
        if usable(body):
            body.left, body.top, body.width, body.height = bounds
        else:
            body = None
    elif usable(body):
        bounds = body.left, body.top, body.width, body.height
    elif not cover and not visual and (spec.bullets or spec.text or not usable(media)):
        fallbacks.append("content")
        body = None
    x, y, w, h = bounds
    if spec.bullets or spec.text:
        if body is None:
            body = slide.shapes.add_textbox(*bounds)
            body.text_frame.word_wrap = True
            media = None
        write(body, spec.text or "\n".join(spec.bullets), 0.25, 20, "body")
        if spec.bullets and not body.is_placeholder:
            for para in body.text_frame.paragraphs:
                props = para._p.get_or_add_pPr()
                props.set("marL", str(Pt(22)))
                props.set("indent", str(-Pt(18)))
                bullet = OxmlElement("a:buChar")
                bullet.set("char", "\u2022")
                props.insert_element_before(bullet, "a:defRPr", "a:extLst")
        if spec.text:
            for para in body.text_frame.paragraphs:
                props = para._p.get_or_add_pPr()
                props.set("marL", "0")
                props.set("indent", "0")
                props.insert_element_before(OxmlElement("a:buNone"), "a:defRPr", "a:extLst")
        if paired and media is None and not visual:
            body.width = w * (48 if spec.image else 35) // 100
            media_width = w * 96 // 100 - body.width
            if spec.visual_side == "left":
                body.left = x + w - body.width
                bounds = x, y, media_width, h
            else:
                bounds = x + w - media_width, y, media_width, h
    if visual:
        bounds = visual
        media = None
    elif usable(media):
        bounds = media.left, media.top, media.width, media.height
    regions = [bounds]
    slots = []
    if spec.image and media is not None and media.placeholder_format.type == PH.PICTURE:
        slots = [media]
    if spec.images:
        if len(pictures) == len(spec.images):
            slots = pictures
            regions = [(p.left, p.top, p.width, p.height) for p in slots]
        elif pictures:
            fallbacks.append("gallery")
        elif len(bodies) == len(spec.images) and all(usable(p) for p in bodies):
            regions = [(p.left, p.top, p.width, p.height) for p in bodies]
    if spec.images and sample and len(sample.gallery) == len(spec.images) and not spec.gallery_columns:
        slots = []
        regions = sample.gallery
        fallbacks[:] = [f for f in fallbacks if f not in ("gallery", "content")]
    if spec.kind == "comparison" and len(bodies) >= 2 and all(usable(p) for p in bodies[:2]):
        regions = [(p.left, p.top, p.width, p.height) for p in bodies[:2]]
    # Unused placeholders otherwise show editing prompts over charts and images.
    for placeholder in list(slide.placeholders):
        if not placeholder.text and not any(p.shape_id == placeholder.shape_id for p in slots):
            slide.shapes._spTree.remove(placeholder._element)
    return slide, regions, slots
