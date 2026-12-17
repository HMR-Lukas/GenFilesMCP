"""Bounded geometry checks supplement the rendered PDF comparison."""
from math import ceil

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt


def _estimated_height(frame, width):
    height = 0
    for paragraph in frame.paragraphs:
        size = paragraph.font.size or Pt(18)
        if paragraph.text:
            lines = sum(max(1, ceil(len(line) * size * 0.49 / width))
                        for line in paragraph.text.split("\v"))
            height += lines * size * 1.15
    return height


def check_slides(source, warnings, skipped):
    deck = Presentation(source)
    limit = len(warnings) + 60
    for number, slide in enumerate(deck.slides, 1):
        boxes = []
        for index, shape in enumerate(slide.shapes):
            if len(warnings) >= limit or index >= 150:
                skipped.append("slide_geometry_limit")
                return
            text = shape.has_text_frame and shape.text.strip()
            if not (text or shape.has_table or shape.has_chart or shape.shape_type == MSO_SHAPE_TYPE.PICTURE):
                continue
            x, y, w, h = shape.left, shape.top, shape.width, shape.height
            if None in (x, y, w, h) or w <= 0 or h <= 0 or shape.rotation:
                skipped.append("slide_geometry_unavailable")
                continue
            target = {"slide": number, "shape_id": shape.shape_id}
            if x < 0 or y < 0 or x + w > deck.slide_width or y + h > deck.slide_height:
                warnings.append({"code": "shape_outside_slide", **target})
            if text and _estimated_height(shape.text_frame, w) > h * 1.05:
                warnings.append({"code": "possible_text_overflow", **target})
            for left, top, right, bottom, other in boxes:
                if min(right, x + w) - max(x, left) > Pt(3) and min(bottom, y + h) - max(y, top) > Pt(3):
                    warnings.append({"code": "possible_shape_overlap", **target, "other_shape_id": other})
                    break
            boxes.append((x, y, x + w, y + h, shape.shape_id))
