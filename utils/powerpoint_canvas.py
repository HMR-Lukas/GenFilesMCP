"""Native PowerPoint objects with explicitly positioned, editable layers."""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from utils.powerpoint_data import add_chart, add_table
from utils.powerpoint_design import legible
from utils.powerpoint_models import CanvasConnector
from utils.powerpoint_template import choose_layout

SHAPES = {"rectangle": MSO_SHAPE.RECTANGLE, "rounded": MSO_SHAPE.ROUNDED_RECTANGLE,
          "ellipse": MSO_SHAPE.OVAL, "diamond": MSO_SHAPE.DIAMOND,
          "chevron": MSO_SHAPE.CHEVRON, "arrow": MSO_SHAPE.RIGHT_ARROW}


def canvas_slide(deck, spec, style):
    if spec.layout_name:
        layout = choose_layout(deck, spec, False)
    else:
        layout = min(deck.slide_layouts, key=lambda item: len(item.placeholders))
    slide = deck.slides.add_slide(layout)
    slide.name = spec.title
    for placeholder in list(slide.placeholders):
        slide.shapes._spTree.remove(placeholder._element)
    if style.background_color:
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(style.background_color.upper())
    return slide


def _shape(slide, item, bounds, style, title):
    is_title = item.type == "title"
    plain = item.type in ("title", "text")
    shapes = slide.shapes
    shape = shapes.add_textbox(*bounds) if plain else shapes.add_shape(SHAPES[item.type], *bounds)
    fill = item.fill or (None if plain or item.stroke else style.accent_color or "087B73")
    shape.shadow.inherit = False
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill.upper())
    else:
        shape.fill.background()
    if item.stroke:
        shape.line.color.rgb = RGBColor.from_string(item.stroke.upper())
        shape.line.width = Pt(item.stroke_pt)
    else:
        shape.line.fill.background()
    if not (item.text or is_title):
        return shape
    frame = shape.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = frame.margin_right = min(Pt(6), bounds[2] // 16) if fill else 0
    frame.margin_top = frame.margin_bottom = 0
    frame.text = title if is_title else item.text
    ink = item.color or legible(style.text_color or "102D40", fill or style.background_color or "FFFFFF")
    for p in frame.paragraphs:
        p.font.name = item.font or (style.heading_font if is_title else None) or style.font_name or "+mn-lt"
        p.font.size = Pt(item.size or (32 if is_title else 18))
        p.font.bold = is_title if item.bold is None else item.bold
        p.font.color.rgb = RGBColor.from_string(ink.upper())
        p.alignment = {"center": PP_ALIGN.CENTER, "left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT}[
            item.align or ("left" if plain else "center")]
        p.space_before = p.space_after = Pt(0)
    return shape


def _connect(slide, item, objects, style):
    a, b = objects[item.start], objects[item.end]
    dx = (b.left + b.width / 2) - (a.left + a.width / 2)
    dy = (b.top + b.height / 2) - (a.top + a.height / 2)
    if abs(dx) >= abs(dy):
        start, end = (3, 1) if dx >= 0 else (1, 3)
    else:
        start, end = (2, 0) if dy >= 0 else (0, 2)
    path = {"straight": MSO_CONNECTOR.STRAIGHT, "elbow": MSO_CONNECTOR.ELBOW, "curve": MSO_CONNECTOR.CURVE}
    line = slide.shapes.add_connector(path[item.path], 0, 0, 1, 1)
    line.begin_connect(a, start)
    line.end_connect(b, end)
    # Ovals have eight connection sites, unlike rectangular shapes.
    for obj, site, tag in ((a, start, "stCxn"), (b, end, "endCxn")):
        if obj._element.xpath('./p:spPr/a:prstGeom[@prst="ellipse"]'):
            line._element.xpath(f".//a:{tag}")[0].set("idx", str(2 * site))
    line.line.color.rgb = RGBColor.from_string((item.stroke or style.accent_color or "087B73").upper())
    line.line.width = Pt(item.stroke_pt)
    if item.arrow:
        tip = OxmlElement("a:tailEnd")
        tip.set("type", "triangle")
        line._element.spPr.get_or_add_ln().append(tip)
    return line


def draw_canvas(slide, spec, dimensions, style, picture):
    objects = {}
    width, height = dimensions
    # Allocate all endpoints before resolving forward connector references.
    for e in spec.elements:
        if isinstance(e, CanvasConnector):
            continue
        x, y = round(width*e.x/100), round(height*e.y/100)
        bounds = (x, y, round(width*(e.x+e.w)/100)-x, round(height*(e.y+e.h)/100)-y)
        if e.type == "image":
            obj = picture(e.image, bounds)
        elif e.type in ("chart", "table"):
            if e.type == "chart":
                add_chart(slide, e.chart, bounds, style)
            else:
                add_table(slide, e.table, bounds, style)
            obj = slide.shapes[-1]
        else:
            obj = _shape(slide, e, bounds, style, spec.title)
        objects[e.id] = obj
    for e in spec.elements:
        if isinstance(e, CanvasConnector):
            objects[e.id] = _connect(slide, e, objects, style)

    layers = {}
    for e in sorted(spec.elements, key=lambda item: item.layer):
        obj = objects[e.id]
        obj.name = "GenFiles canvas " + e.id
        layers.setdefault((e.group, e.group or e.id), []).append(obj)
    for (group, name), members in layers.items():
        if group:
            shape = slide.shapes.add_group_shape(members)
            shape.name = name
        else:
            shape = members[0]
        slide.shapes._spTree.insert_element_before(shape._element, "p:extLst")
