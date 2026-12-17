"""Editable PowerPoint shapes positioned inside the chosen layout's content area."""
from math import ceil

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt


def _grid(bounds, columns, rows, gap):
    x, y, w, h = bounds
    width = (w - gap * (columns - 1)) // columns
    height = (h - gap * (rows - 1)) // rows
    for i in range(columns * rows):
        yield x + i % columns * (width + gap), y + i // columns * (height + gap), width, height


def add_section_content(slide, spec, regions, style):
    x, y, w, h = regions[0]
    items, kind = spec.items, spec.kind
    count = len(items)
    scale = min(1.15, w / Pt(700), h / Pt(350))
    if len(regions) == 2:
        scale = min(1.15, (w + regions[1][2]) / Pt(700), h / Pt(350))
    if scale < 0.3 or any(width < Pt(60) or height < Pt(80) for _, _, width, height in regions):
        raise ValueError(f"Choose a larger content layout for {kind}.")
    gap = round(Pt(14) * scale)

    def color(target, accent):
        custom = style.accent_color if accent else style.text_color
        if custom:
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

    def text(value, left, top, width, height, size, *, bold=False, accent=False, center=False,
             anchor=MSO_ANCHOR.MIDDLE):
        if not value:
            return
        box = slide.shapes.add_textbox(round(left), round(top), round(width), round(height))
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
            p.font.name = style.font_name or ("+mn-lt" if style.uses_template else "Calibri")
            p.font.size = Pt(points)
            p.font.bold = bold
            color(p.font.color, accent)

    if kind in ("agenda", "summary", "roadmap"):
        row = min(h // count, round(Pt(100) * scale))
        for i, item in enumerate(items):
            top = y + row * i
            if kind == "agenda":
                text(f"{i+1:02}", x, top, w * .09, row, 23, bold=True, accent=True)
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
