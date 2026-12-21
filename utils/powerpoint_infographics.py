"""Editable PowerPoint infographics inside a single content placeholder."""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from utils.powerpoint_design import blend, legible
from utils.powerpoint_layout import height
from utils.powerpoint_models import STAGE_KINDS


def _label(shape, title, detail, style, color, *, width=None, center=True, size=20):
    """Fit the two paragraphs as a unit so the text travels with its shape."""
    frame = shape.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.word_wrap = True
    frame.margin_top = frame.margin_bottom = Pt(2)
    frame.margin_left = frame.margin_right = Pt(6) if center else 0
    available = (width or shape.width) / Pt(1) - (15 if center else 3)
    if available < 24:
        raise ValueError("Choose a wider content layout for this diagram.")
    for pt in range(size, 12, -1):
        small = max(12, pt-4)
        needed = height(title, available, pt)
        if detail:
            needed += height(detail, available, small) + 3
        if needed <= shape.height/Pt(1)-4:
            break
    else:
        raise ValueError(f"Shorten the diagram label or description for '{title}' or choose a larger layout.")
    for i, value in enumerate((title, detail)):
        if not value:
            continue
        p = frame.add_paragraph() if i else frame.paragraphs[0]
        p.text = value
        p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
        p.space_before = Pt(3 if i else 0)
        p.space_after = Pt(0)
        p.line_spacing = 1.0
        p.font.name = (style.heading_font if not i else None) or style.font_name or "+mn-lt"
        p.font.size = Pt(small if i else pt)
        p.font.bold = not i
        p.font.color.rgb = RGBColor.from_string(color)


def _fill(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color)
    shape.line.fill.background()
    shape.shadow.inherit = False


def _stages(slide, spec, bounds, style, paper, ink, accent):
    # These are ordinal levels. Area does not encode the supplied value.
    x, y, w, h = bounds
    n = len(spec.items)
    gap = Pt(5)
    step = (h + gap) // n
    wide = w * 46 // 100
    center = x + wide // 2
    def level(j):
        return round(wide * (1 - .63*j/n))

    for i, item in enumerate(spec.items):
        index = i if spec.kind == "funnel" else n-1-i
        top = y + step*i
        a, b = level(index)//2, level(index+1)//2
        if spec.kind == "pyramid":
            a, b = b, a
        path = slide.shapes.build_freeform(center-a, top)
        path.add_line_segments([(center+a, top), (center+b, top+step-gap),
                                (center-b, top+step-gap)], close=True)
        band = path.convert_to_shape()
        band.name = f"GenFiles {spec.kind} {i+1}"
        fill = blend(accent, paper, .67*index/(n-1))
        _fill(band, fill)
        _label(band, item.value or str(i+1), "", style, legible("FFFFFF", fill, ink),
               width=min(a, b)*2, size=24)
        label = slide.shapes.add_textbox(x+w//2, top, w//2, step-gap)
        _label(label, item.label, item.text, style, ink, center=False)


def _connect(slide, start, end, color, horizontal=False, arrow=False):
    connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
    connector.begin_connect(start, 3 if horizontal else 2)
    connector.end_connect(end, 1 if horizontal else 0)
    connector.line.color.rgb = RGBColor.from_string(color)
    connector.line.width = Pt(1.8)
    if arrow:
        tip = OxmlElement("a:tailEnd")
        tip.set("type", "triangle")
        connector._element.spPr.get_or_add_ln().append(tip)


def draw_infographic(slide, spec, bounds, style):
    x, y, w, h = bounds
    paper = style.background_color or "FFFFFF"
    ink = style.text_color or "102D40"
    accent = style.accent_color or "087B73"
    if spec.kind in STAGE_KINDS:
        _stages(slide, spec, bounds, style, paper, ink, accent)
        return
    flow = spec.kind == "flowchart"
    count = len(spec.items)
    if flow:
        children = [[i+1] if i+1 < count else [] for i in range(count)]
        levels = list(range(count))
        gap = min(Pt(32), w//(count*5))
        width = (w - gap*(count-1))//count
        box_h = min(Pt(168), h)
        boxes = [(x+i*(width+gap), y+(h-box_h)//2, width, box_h) for i in levels]
    else:
        children, levels = spec.tree()
        # Allocate disjoint horizontal slots for each subtree in input order.
        slots = children.count([])
        centers = [0]*count

        def place(i, left):
            right = left
            for child in children[i]:
                right = place(child, right)
            if not children[i]:
                right += 1
            centers[i] = x + w*(left+right)//(2*slots)
            return right

        place(0, 0)
        width = min(Pt(308), w//slots-Pt(14))
        depth = max(levels)
        box_h = min(Pt(110), (h-depth*Pt(32))//(depth+1))
        gap = min(Pt(70), (h-box_h*(depth+1))//depth)
        origin = y + (h-box_h*(depth+1)-gap*depth)//2
        boxes = [(cx-width//2, origin+level*(box_h+gap), width, box_h)
                 for cx, level in zip(centers, levels)]
    if min(width, box_h) < Pt(35):
        raise ValueError("Choose a larger placeholder for this diagram.")
    nodes = []
    for i, (item, rect) in enumerate(zip(spec.items, boxes)):
        node = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *rect)
        node.name = f"GenFiles {spec.kind} {i+1}"
        primary = not i or (flow and i == count-1)
        fill = accent if primary else blend(paper, accent, .22 if children[i] else .11)
        _fill(node, fill)
        _label(node, item.label, item.text, style, legible("FFFFFF" if primary else ink, fill, ink))
        nodes.append(node)
    for i, group in enumerate(children):
        for child in group:
            _connect(slide, nodes[i], nodes[child], legible(accent, paper, ink),
                     horizontal=flow, arrow=spec.kind != "org_chart")
