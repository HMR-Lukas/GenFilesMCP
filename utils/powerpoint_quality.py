"""Bounded geometry checks supplement the rendered PDF comparison."""
from bisect import bisect_right
from itertools import accumulate
from math import ceil
import re
import unicodedata
from hashlib import sha256
from dataclasses import dataclass, field
from collections import Counter

from pptx import Presentation
from pptx.shapes.picture import Picture
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt
from utils.powerpoint_design import luminance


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
    sample_number: int | None = None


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
        return {"status": "review" if warnings else "matched", "layouts": layouts, "warnings": warnings,
                "sample_slides": [ref.sample_number for ref in expected]}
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


def _labels(value):
    return re.findall(r"\w+|[%\u20ac\u00a3$]", unicodedata.normalize("NFKC", value).casefold())


def _check_data(shape, number, centers, warnings, skipped):
    """Match rendered values inside each native object, even if they recur elsewhere."""
    if shape.rotation or None in (shape.left, shape.top, shape.width, shape.height):
        return
    target = {"slide": number, "shape_id": shape.shape_id}
    words = [(tokens, x-shape.left, y-shape.top) for tokens, x, y in centers
             if shape.left <= x <= shape.left+shape.width and shape.top <= y <= shape.top+shape.height]
    if shape.has_table:
        table = shape.table
        if len(table.rows) * len(table.columns) > 400:
            skipped.append("slide_table_limit")
            return
        xs = list(accumulate(c.width for c in table.columns))
        ys = list(accumulate(r.height for r in table.rows))
        seen = {}
        for tokens, x, y in words:
            key = bisect_right(ys, y), bisect_right(xs, x)
            seen.setdefault(key, Counter()).update(tokens)
        missing = []
        for i, row in enumerate(table.rows):
            for j, cell in enumerate(row.cells):
                if cell.is_spanned or cell.is_merge_origin:
                    if "merged_slide_cells" not in skipped:
                        skipped.append("merged_slide_cells")
                    continue
                if Counter(_labels(cell.text)) - seen.get((i, j), Counter()):
                    missing.append({"row": i, "column": j})
        if missing:
            warnings.append({"code": "check_slide_cells", **target, "count": len(missing), "cells": missing[:8]})
    elif shape.has_chart:
        chart = shape.chart
        if len(chart.plots) != 1 or not chart.series:
            skipped.append("complex_slide_chart")
            return
        if not chart.has_legend and not chart._chartSpace.xpath(".//c:catAx"):
            return
        labels = chart._chartSpace.xpath(".//c:ser[1]/c:cat/c:strRef/c:strCache/c:pt/c:v")
        if not labels or len(labels) > 100:
            skipped.append("slide_chart_categories")
            return
        available = Counter(t for tokens, _, _ in words for t in tokens)
        missing = []
        for label in labels:
            wanted = Counter(_labels(label.text or ""))
            if wanted - available:
                missing.append((label.text or "")[:60])
            available.subtract(wanted)
        if missing:
            warnings.append({"code": "check_slide_chart_labels", **target, "examples": missing[:5]})


def _photo_sample(slide, skipped):
    """Sample an uncropped embedded background only. Ignore template art and external links."""
    from io import BytesIO
    from PIL import Image

    fills = slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill")
    if len(fills) != 1 or fills[0].find(qn("a:srcRect")) is not None:
        return None
    try:
        rel = fills[0].find(qn("a:blip")).get(qn("r:embed"))
        with Image.open(BytesIO(slide.part.related_part(rel).blob), formats=["JPEG", "PNG"]) as source:
            if source.width*source.height <= 6_000_000:
                return source.resize((160, 90)).convert("RGB")
    except (ValueError, KeyError, OSError, AttributeError, SyntaxError, Image.DecompressionBombError):
        pass
    skipped.append("background_contrast_unverified")
    return None


def inspectable_shapes(slide):
    """Include children of untransformed groups in the slide coordinate system."""
    if len(slide.shapes) > 150:
        return slide.shapes
    shapes = list(slide.shapes)
    for group in slide.shapes:
        if not hasattr(group, "shapes") or len(shapes) + len(group.shapes) > 150:
            continue
        transforms = group._element.xpath("./p:grpSpPr/a:xfrm")
        if not transforms or any(transforms[0].get(k) not in (None, "0", "false") for k in ("rot", "flipH", "flipV")):
            continue
        transform = transforms[0]
        if all(transform.find(qn("a:" + tag)) is not None for tag in ("off", "chOff", "ext", "chExt")):
            if all(transform.find(qn("a:" + a)).attrib == transform.find(qn("a:" + b)).attrib
                   for a, b in (("off", "chOff"), ("ext", "chExt"))):
                shapes.extend(group.shapes)
    return shapes


def _rendered_warnings(deck, slide, number, page, warnings, skipped, shapes):
    """Map unique rendered words back to their text boxes in slide coordinates."""
    width, height, words = page
    if len(words) > 1500 or not width or not height or len(shapes) > 150:
        skipped.append("slide_word_limit")
        return
    photo = _photo_sample(slide, skipped)
    inks = {}
    low_contrast = set()
    source_words = Counter()
    owners = {}
    for shape in shapes:
        if not shape.has_text_frame or shape.rotation:
            continue
        bounds = (shape.left, shape.top, shape.width, shape.height)
        if None in bounds:
            continue
        if photo is not None and not shape._element.xpath("./p:spPr/a:solidFill"):
            colors = set(shape._element.xpath("./p:txBody/a:p/a:pPr/a:defRPr/a:solidFill/a:srgbClr/@val"))
            if len(colors) == 1 and re.fullmatch(r"[a-fA-F0-9]{6}", next(iter(colors))):
                inks[shape.shape_id] = luminance(colors.pop())
        for token in shape.text.split():
            if len(token) >= 3:
                source_words[token] += 1
                owners[token] = (shape.shape_id, bounds)
    counts = Counter(t for t, *_ in words)
    sx, sy = deck.slide_width / width, deck.slide_height / height
    centers = [(_labels(text), (x+right)*sx/2, (y+bottom)*sy/2) for text, x, y, right, bottom in words]
    for shape in shapes:
        if shape.has_table or shape.has_chart:
            _check_data(shape, number, centers, warnings, skipped)
    overflow, overlap = set(), set()
    active = []
    for token, x, y, right, bottom in sorted(words, key=lambda word: word[2]):
        if source_words[token] != 1 or counts[token] != 1:
            continue
        sid, (left, top, w, h) = owners[token]
        if sid in inks:
            dim = 0
            for fraction in (.2, .5, .8):
                ix = min(159, max(0, int(160*(x+fraction*(right-x))/width)))
                iy = min(89, max(0, int(45*(y+bottom)/height)))
                bg = luminance(bytes(photo.getpixel((ix, iy))).hex())
                dim += (max(bg, inks[sid])+.05)/(min(bg, inks[sid])+.05) < 3
            if dim >= 2:
                low_contrast.add(sid)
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
    for sid in sorted(low_contrast)[:20]:
        warnings.append({"code": "possible_low_photo_contrast", "slide": number, "shape_id": sid})
    for sid in sorted(overflow):
        warnings.append({"code": "rendered_text_overflow", "slide": number, "shape_id": sid})
    for sid, other in sorted(overlap)[:20]:
        warnings.append({"code": "rendered_text_overlap", "slide": number, "shape_id": sid,
                         "other_shape_id": other})
    if len(overlap) > 20:
        skipped.append("slide_overlap_limit")


def check_slides(source, warnings, skipped, slide_boxes=None, contrast=None):
    deck = Presentation(source)
    limit = len(warnings) + 60
    for number, slide in enumerate(deck.slides, 1):
        shapes = inspectable_shapes(slide)
        if slide_boxes and len(slide_boxes) == len(deck.slides):
            _rendered_warnings(deck, slide, number, slide_boxes[number-1], warnings, skipped, shapes)
            if contrast is not None and len(shapes) <= 150:
                contrast.collect(number, shapes, slide_boxes[number-1])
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
        for index, shape in enumerate(shapes):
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
