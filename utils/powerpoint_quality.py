"""Bounded geometry checks supplement the rendered PDF comparison."""
from math import ceil
from hashlib import sha256
from dataclasses import dataclass, field
from collections import Counter

from pptx import Presentation
from pptx.shapes.picture import Picture
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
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
    pictures: dict[int, tuple] = field(default_factory=dict)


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
            if reference.pictures:
                actual = {s.shape_id: s for s in slide.shapes if isinstance(s, Picture)}
                for shape_id, (area, placeholder) in reference.pictures.items():
                    picture = actual.get(shape_id)
                    if (picture is None or picture.is_placeholder != placeholder or not _inside(picture, area)):
                        warnings.append({"code": "template_picture_bounds", "slide": number, "shape_id": shape_id})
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


def _rendered_warnings(deck, slide, number, page, warnings, skipped):
    """Map unique rendered words back to their text boxes in slide coordinates."""
    width, height, words = page
    if len(words) > 1500 or not width or not height or len(slide.shapes) > 150:
        skipped.append("slide_word_limit")
        return
    source_words = Counter()
    owners = {}
    for shape in slide.shapes:
        if not shape.has_text_frame or shape.rotation:
            continue
        bounds = (shape.left, shape.top, shape.width, shape.height)
        if None in bounds:
            continue
        for token in shape.text.split():
            if len(token) >= 3:
                source_words[token] += 1
                owners[token] = (shape.shape_id, bounds)
    counts = Counter(t for t, *_ in words)
    sx, sy = deck.slide_width / width, deck.slide_height / height
    overflow, overlap = set(), set()
    active = []
    for token, x, y, right, bottom in sorted(words, key=lambda word: word[2]):
        if source_words[token] != 1 or counts[token] != 1:
            continue
        sid, (left, top, w, h) = owners[token]
        # Ignore font ascenders and descenders just outside the text frame.
        if (x * sx < left - Pt(4) or right * sx > left + w + Pt(4) or
                not top - Pt(2) <= (y + bottom) * sy / 2 <= top + h + Pt(2)):
            overflow.add(sid)
        active = [a for a in active if a[4] > y]
        for other, ox, oy, end, base in active:
            if (sid != other and min(end, right) - max(x, ox) > 2 and
                    min(base, bottom) - y > .35 * min(base - oy, bottom - y)):
                overlap.add(tuple(sorted((sid, other))))
        active.append((sid, x, y, right, bottom))
    for sid in sorted(overflow):
        warnings.append({"code": "rendered_text_overflow", "slide": number, "shape_id": sid})
    for sid, other in sorted(overlap)[:20]:
        warnings.append({"code": "rendered_text_overlap", "slide": number, "shape_id": sid,
                         "other_shape_id": other})
    if len(overlap) > 20:
        skipped.append("slide_overlap_limit")


def check_slides(source, warnings, skipped, slide_boxes=None):
    deck = Presentation(source)
    limit = len(warnings) + 60
    for number, slide in enumerate(deck.slides, 1):
        if slide_boxes and len(slide_boxes) == len(deck.slides):
            _rendered_warnings(deck, slide, number, slide_boxes[number-1], warnings, skipped)
        blips = slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip")
        for blip in blips:
            try:
                w, h = slide.part.related_part(blip.get(qn("r:embed"))).image.size
                if blip.getparent().find(qn("a:srcRect")) is not None:
                    skipped.append("background_crop_unverified")
                elif abs(w * deck.slide_height / (h * deck.slide_width) - 1) > .02:
                    warnings.append({"code": "background_aspect_ratio", "slide": number})
            except (ValueError, KeyError, OSError, AttributeError):
                skipped.append("background_dimensions_unavailable")
        boxes = []
        for index, shape in enumerate(slide.shapes):
            if len(warnings) >= limit or index >= 150:
                skipped.append("slide_geometry_limit")
                return
            text = shape.has_text_frame and shape.text.strip()
            if not (text or shape.has_table or shape.has_chart or isinstance(shape, Picture)):
                continue
            x, y, w, h = shape.left, shape.top, shape.width, shape.height
            if None in (x, y, w, h) or w <= 0 or h <= 0 or shape.rotation:
                skipped.append("slide_geometry_unavailable")
                continue
            target = {"slide": number, "shape_id": shape.shape_id}
            if isinstance(shape, Picture):
                try:
                    pixels_x, pixels_y = shape.image.size
                    visible_w = pixels_x * (1 - shape.crop_left - shape.crop_right)
                    visible_h = pixels_y * (1 - shape.crop_top - shape.crop_bottom)
                    if min(visible_w, visible_h) <= 0 or abs(w * visible_h / (h * visible_w) - 1) > .02:
                        warnings.append({"code": "picture_aspect_ratio", **target})
                except (ValueError, KeyError, OSError, AttributeError):
                    skipped.append("picture_dimensions_unavailable")
            if x < 0 or y < 0 or x + w > deck.slide_width or y + h > deck.slide_height:
                warnings.append({"code": "shape_outside_slide", **target})
            if text and _estimated_height(shape.text_frame, w) > h * 1.05:
                warnings.append({"code": "possible_text_overflow", **target})
            for left, top, right, bottom, other in boxes:
                if min(right, x + w) - max(x, left) > Pt(3) and min(bottom, y + h) - max(y, top) > Pt(3):
                    warnings.append({"code": "possible_shape_overlap", **target, "other_shape_id": other})
                    break
            boxes.append((x, y, x + w, y + h, shape.shape_id))
