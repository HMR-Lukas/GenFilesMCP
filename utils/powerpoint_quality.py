"""Bounded geometry checks supplement the rendered PDF comparison."""
from math import ceil
from hashlib import sha256
from dataclasses import dataclass, field

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Pt


def template_signature(layout):
    """Capture the original layout, master and theme before adding slide content."""
    master = layout.slide_master
    parts = [layout.part, master.part]
    parts.extend(rel.target_part for rel in master.part.rels.values()
                 if rel.reltype == RT.THEME and not rel.is_external)
    return tuple((str(part.partname), sha256(part.blob).digest()) for part in parts)


@dataclass
class TemplateExpectation:
    signature: tuple
    requested: str | None
    fallbacks: list[str] = field(default_factory=list)
    regions: list[tuple] = field(default_factory=list)
    content_ids: set[int] = field(default_factory=set)


def _inside(shape, region):
    x, y, w, h = region
    return (shape.left >= x - 1 and shape.top >= y - 1 and
            shape.left + shape.width <= x + w + 1 and shape.top + shape.height <= y + h + 1)


def compare_template(source, dimensions, expected):
    """Reopen the delivered package and report structural differences and fallbacks."""
    try:
        deck = Presentation(source)
        warnings, layouts = [], []
        if dimensions != (deck.slide_width, deck.slide_height):
            warnings.append({"code": "template_page_size_changed"})
        if len(expected) != len(deck.slides):
            warnings.append({"code": "template_slide_count_changed"})
        for number, (slide, reference) in enumerate(zip(deck.slides, expected), 1):
            layout = slide.slide_layout
            layouts.append(layout.name)
            if (template_signature(layout) != reference.signature or
                    (reference.requested and layout.name != reference.requested)):
                warnings.append({"code": "template_design_changed", "slide": number})
            if reference.fallbacks:
                warnings.append({"code": "template_placeholder_fallback", "slide": number,
                                 "roles": reference.fallbacks})
            if reference.content_ids:
                inside = {s.shape_id for s in slide.shapes if s.shape_id in reference.content_ids and
                          any(_inside(s, region) for region in reference.regions)}
                if inside != reference.content_ids:
                    warnings.append({"code": "template_content_bounds", "slide": number,
                                     "shape_ids": sorted(reference.content_ids - inside)})
        return {"status": "review" if warnings else "matched", "layouts": layouts, "warnings": warnings}
    finally:
        source.seek(0)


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
