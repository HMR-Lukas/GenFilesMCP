"""Editable PowerPoint shapes positioned inside the chosen layout's content area."""
from math import ceil

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt

from utils.powerpoint_design import legible
from utils.powerpoint_models import TREE_KINDS, STAGE_KINDS
from utils.powerpoint_infographics import draw_infographic


def _grid(bounds, columns, rows, gap):
    x, y, w, h = bounds
    width = (w - gap * (columns - 1)) // columns
    height = (h - gap * (rows - 1)) // rows
    for i in range(columns * rows):
        yield x + i % columns * (width + gap), y + i // columns * (height + gap), width, height


def add_section_content(slide, spec, regions, style, composition=None, *, links=None):
    x, y, w, h = regions[0]
    items, kind = spec.items, spec.kind
    if kind in TREE_KINDS or kind in STAGE_KINDS:
        return draw_infographic(slide, spec, regions[0], style)
    count = len(items)
    scale = min(1.15, w / Pt(700), h / Pt(350))
    if len(regions) == 2:
        scale = min(1.15, (w + regions[1][2]) / Pt(700), h / Pt(350))
    if scale < 0.3 or any(width < Pt(60) or height < Pt(80) for _, _, width, height in regions):
        raise ValueError(f"Choose a larger content layout for {kind}.")
    gap = round(Pt(14) * scale)

    def color(target, accent, *, for_text=False):
        custom = style.accent_color if accent else style.text_color
        if custom:
            if for_text and accent and style.background_color:
                custom = legible(custom, style.background_color, style.text_color)
            target.rgb = RGBColor.from_string(custom.upper())
        elif style.uses_template:
            target.theme_color = MSO_THEME_COLOR.ACCENT_1 if accent else MSO_THEME_COLOR.TEXT_1
        else:
            target.rgb = RGBColor.from_string("087B73" if accent else "102D40")

    def mark(left, top, width, height, shape=MSO_SHAPE.RECTANGLE):
        obj = slide.shapes.add_shape(shape, round(left), round(top), round(width), round(height))
        obj.fill.solid()
        color(obj.fill.fore_color, True)
        obj.line.fill.background()
        obj.shadow.inherit = False

    target = None

    def text(value, left, top, width, height, size, *, bold=False, accent=False, center=False,
             anchor=MSO_ANCHOR.MIDDLE):
        if not value:
            return
        box = slide.shapes.add_textbox(round(left), round(top), round(width), round(height))
        if target and links is not None:
            links.append((box, target))
        frame = box.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.vertical_anchor = anchor
        frame.text = value
        points = max(11, round(size * scale))
        while points > 11:
            lines = sum(max(1, ceil(len(line) * Pt(points) * 0.55 / width)) for line in value.split("\n"))
            if lines * Pt(points) * 1.25 <= height:
                break
            points -= 1
        for p in frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
            p.space_before = p.space_after = Pt(0)
            p.font.name = (style.heading_font if bold else None) or style.font_name or ("+mn-lt" if style.uses_template else "Calibri")
            p.font.size = Pt(points)
            p.font.bold = bold
            color(p.font.color, accent, for_text=True)

    if composition == "big_number":
        item = items[0]
        text(item.value, x, y, w, h*.49, 90, bold=True, accent=True, center=True)
        text(item.label, x, y+h*.49, w, h*.19, 28, bold=True, center=True)
        text(item.text, x+w*.09, y+h*.7, w*.82, h*.3, 21, center=True, anchor=MSO_ANCHOR.TOP)
        return

    if composition == "dashboard":
        # A narrow rail beside the chart still uses normal-sized type.
        scale = 1
        row = h / count
        for i, item in enumerate(items):
            top = y + row*i
            split = .55 if item.text else 1
            text(item.value, x, top, w*.43, row*split, 27, accent=True, bold=True)
            text(item.label, x+w*.46, top, w*.54, row*split, 17, bold=True)
            text(item.text, x, top+row*split, w, row*(1-split), 15, anchor=MSO_ANCHOR.TOP)
        return

    if composition in ("index", "steps", "before_after"):
        rows = ceil(count/2) if composition == "index" else count
        cells = _grid(regions[0], 2 if composition == "index" else 1, rows, gap)
        for i, (item, (left, top, width, row)) in enumerate(zip(items, cells)):
            target = item.target_slide
            number = composition != "before_after"
            if number:
                text(f"{spec._agenda_offset+i+1:02}", left, top, width*.12, row, 23, bold=True, accent=True)
            start = left + (width*.14 if number else 0)
            if composition == "index":
                text(item.label, start, top, width*.85, row*(.42 if item.text else 1), 19, bold=True)
                text(item.text, start, top+row*.43, width*.85, row*.57, 16, anchor=MSO_ANCHOR.TOP)
            else:
                text(item.label, start, top, width*(.33 if number else .39), row, 21, bold=True, accent=True)
                text(item.text, left+width*.49, top, width*.51, row, 18)
        return

    if composition in ("bento", "brief"):
        if composition == "bento":
            cells = [(x, y, w*.46, h), (x+w*.5, y, w*.5, h*.47),
                     (x+w*.5, y+h*.53, w*.5, h*.47)]
        else:
            cols = count if count <= 3 else 3 if count == 5 else 2
            cells = _grid(regions[0], cols, ceil(count/cols), gap)
        for i, (item, (left, top, width, row)) in enumerate(zip(items, cells)):
            lead = i == 0 and composition == "bento"
            text(item.label, left, top, width, row*(.4 if item.text else 1),
                 32 if lead else 22, bold=True, accent=True,
                 anchor=MSO_ANCHOR.BOTTOM if item.text else MSO_ANCHOR.MIDDLE)
            text(item.text, left, top+row*.44, width, row*.56, 22 if lead else 17,
                 anchor=MSO_ANCHOR.TOP)
        return


    if kind in ("agenda", "summary", "roadmap"):
        row = min(h // count, round(Pt(100) * scale))
        for i, item in enumerate(items):
            top = y + row * i
            target = item.target_slide
            if kind == "agenda":
                text(f"{spec._agenda_offset+i+1:02}", x, top, w * .09, row, 23, bold=True, accent=True)
            else:
                mark(x, top + row * .18, gap * .3, row * .64)
            start = x + w * (.10 if kind == "agenda" else .04)
            label_width = w * .34 if item.text else x + w - start
            text(item.label, start, top, label_width, row, 19, bold=True, accent=kind == "roadmap")
            text(item.text, x + w * .47, top, w * .53, row, 16)
        return

    if kind in ("timeline", "process"):
        line = y + h * .4
        if kind == "timeline":
            mark(x + w / (2 * count), line, w - w / count, Pt(1.5))
        for i, item in enumerate(items):
            mid = x + (i + .5) * w / count
            width = w / count - gap
            left = mid - width / 2
            if kind == "timeline":
                mark(mid - gap / 2, line - gap / 2, gap, gap, MSO_SHAPE.OVAL)
            elif i < count - 1:
                mark(mid + w / (2 * count) - gap / 2, line - 2 * gap, gap, 2 * gap, MSO_SHAPE.CHEVRON)
            text(item.label, left, y, width, h * .4 - gap, 22, bold=True, accent=True, center=True,
                 anchor=MSO_ANCHOR.BOTTOM)
            text(item.text, left, line + gap, width, h * .6 - gap, 18, center=True, anchor=MSO_ANCHOR.TOP)
        return

    columns = 2 if kind == "swot" else count
    cells = regions if len(regions) == 2 else _grid(regions[0], columns, ceil(count / columns), gap)
    for item, (left, top, width, height) in zip(items, cells):
        mark(left, top + gap, width, Pt(3))
        if kind == "kpi":
            text(item.value, left, top + height * .08, width, height * .32, 46, bold=True, accent=True,
                 center=True, anchor=MSO_ANCHOR.BOTTOM)
            text(item.label, left, top + height * .4, width, height * .2, 20, bold=True, center=True)
            text(item.text, left, top + height * .6, width, height * .4, 17, center=True, anchor=MSO_ANCHOR.TOP)
        else:
            text(item.label, left, top + gap, width, height * .36 - gap, 23, bold=True, accent=True,
                 anchor=MSO_ANCHOR.BOTTOM)
            text(item.text, left, top + height * .36 + gap, width, height * .64 - gap, 19, anchor=MSO_ANCHOR.TOP)
