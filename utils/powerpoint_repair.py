"""Try bounded layout corrections and retain only a verified improvement."""
from collections import Counter, defaultdict
from io import BytesIO
import json
from math import ceil
from zipfile import ZipFile, ZIP_DEFLATED

from pptx import Presentation
from pptx.shapes.picture import Picture
from pptx.util import Pt
from pptx.dml.color import RGBColor

from utils.powerpoint_contrast import text_ink
from utils.powerpoint_design import legible
from utils.powerpoint_quality import compare_template, _estimated_height, inspectable_shapes


OVERFLOW = {"possible_text_overflow", "rendered_text_overflow"}
OVERLAP = {"possible_shape_overlap", "rendered_text_overlap"}
CONTRAST = "rendered_low_contrast"
FIXABLE = OVERFLOW | OVERLAP | {CONTRAST, "shape_outside_slide", "picture_aspect_ratio"}


def _box(shape):
    return shape.left, shape.top, shape.width, shape.height


def _intersects(rect, other):
    x, y, w, h = rect
    a, b, c, d = other
    return min(x+w, a+c) > max(x, a) and min(y+h, b+d) > max(y, b)


def _place(shape, region, obstacles, distorted):
    """Choose the closest free location. Preserve the visible crop of pictures."""
    x, y, w, h = _box(shape)
    left, top, width, height = region
    if distorted:
        px, py = shape.image.size
        aspect = px * (1 - shape.crop_left - shape.crop_right) / (py * (1 - shape.crop_top - shape.crop_bottom))
        if aspect <= 0:
            return False
        w, h = min(w, round(h * aspect)), min(h, round(w / aspect))
    margin = Pt(4)
    scales = (1, .95, .9, .85, .8) if isinstance(shape, Picture) else (1,)
    best = None
    for scale in scales:
        a, b = round(w * scale), round(h * scale)
        if a > width or b > height or min(a, b) <= 0:
            continue
        cx = min(max(left, x), left + width - a)
        cy = min(max(top, y), top + height - b)
        points = [(cx, cy)]
        for ox, oy, ow, oh in obstacles:
            if _intersects((cx, cy, a, b), (ox, oy, ow, oh)):
                points.extend([(ox - a - margin, cy), (ox + ow + margin, cy),
                               (cx, oy - b - margin), (cx, oy + oh + margin)])
        for tx, ty in points:
            if tx < left or ty < top or tx + a > left + width or ty + b > top + height:
                continue
            distance = abs(tx - x) + abs(ty - y)
            if distance > Pt(96) or any(_intersects((tx, ty, a, b), o) for o in obstacles):
                continue
            score = distance + (1 - scale) * (w + h)
            if best is None or score < best[0]:
                best = score, (tx, ty, a, b)
    if not best or best[1] == _box(shape):
        return False
    shape.left, shape.top, shape.width, shape.height = best[1]
    return True


def _shrink(shape):
    paragraphs = [p for p in shape.text_frame.paragraphs if p.text]
    if not paragraphs or any(not p.font.size or p.font.size < Pt(15) for p in paragraphs):
        return None
    if any(run.font.size is not None for p in paragraphs for run in p.runs):
        return None
    initial = [p.font.size.pt for p in paragraphs]
    for percent in (95, 90, 85, 80, 75):
        sizes = [max(14, ceil(size * .75), round(size * percent / 100)) for size in initial]
        for p, size in zip(paragraphs, sizes):
            p.font.size = Pt(size)
        if _estimated_height(shape.text_frame, shape.width) <= shape.height:
            return {"from_pt": sorted(set(initial)), "to_pt": sorted(set(sizes))}
    for p, size in zip(paragraphs, initial):
        p.font.size = Pt(size)
    return None


def candidate_copy(source, warnings, expected=(), *, limit=30):
    colors = {}
    targets = defaultdict(lambda: defaultdict(set))
    for warning in warnings:
        code = warning["code"]
        if code not in FIXABLE:
            continue
        if code == CONTRAST:
            colors[warning["slide"], warning["shape_id"]] = warning
        ids = targets[warning["slide"]]
        ids[warning["shape_id"]].add(code)
        if code in OVERLAP:
            ids[warning["other_shape_id"]].add(code)
    if not targets:
        return None
    deck = Presentation(source)
    # python-pptx normalizes filenames when opening the slides collection.
    original = {part: str(part.partname).lstrip("/") for part in deck.part.package.iter_parts()}
    changed, actions = {}, []
    for number, issues in targets.items():
        slide = deck.slides[number - 1]
        if len(slide.shapes) > 150:
            continue
        shapes = [s for s in inspectable_shapes(slide) if None not in _box(s)]
        grouped = {s.shape_id for s in shapes} - {s.shape_id for s in slide.shapes}
        connected = set(slide._element.xpath(".//a:stCxn/@id | .//a:endCxn/@id"))
        # Try pictures first, so neighboring labels can stay in their original positions.
        for shape in sorted(shapes, key=lambda s: not isinstance(s, Picture)):
            sid = shape.shape_id
            if sid not in issues or shape.rotation or len(actions) >= limit:
                continue
            picture = isinstance(shape, Picture)
            text = shape.has_text_frame and shape.text.strip()
            if not (picture or text):
                continue
            codes = issues[sid]
            action = {"slide": number, "shape_id": sid}
            if CONTRAST in codes:
                warning = colors[number, sid]
                if text_ink(shape) == warning["foreground"]:
                    ink = legible(warning["foreground"], warning["background"])
                    for paragraph in shape.text_frame.paragraphs:
                        paragraph.font.color.rgb = RGBColor.from_string(ink)
                    action.update(from_color=warning["foreground"], to_color=ink)
            if text and codes & OVERFLOW:
                sizes = _shrink(shape)
                if sizes:
                    action["font"] = sizes
            # A canvas may intentionally overlay text, images and native connectors.
            movable = (not shape.is_placeholder and sid not in grouped and str(sid) not in connected
                       and not shape.name.startswith("GenFiles canvas "))
            if movable and codes - OVERFLOW - {CONTRAST}:
                region = (0, 0, deck.slide_width, deck.slide_height)
                if expected and picture and sid in expected[number-1].pictures:
                    region = expected[number-1].pictures[sid][0]
                obstacles = [_box(s) for s in shapes if s.shape_id != sid]
                before = _box(shape)
                if _place(shape, region, obstacles, "picture_aspect_ratio" in codes):
                    action["from_pt"] = [round(v / Pt(1), 2) for v in before]
                    action["to_pt"] = [round(v / Pt(1), 2) for v in _box(shape)]
            if "font" in action or "to_pt" in action or "to_color" in action:
                actions.append(action)
                changed[original[slide.part]] = slide.part.blob
    if not actions:
        return None
    # Keep untouched parts, including master XML and media, byte-for-byte identical.
    output = BytesIO()
    with ZipFile(source) as src, ZipFile(output, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, changed[name] if name in changed else src.read(name))
    output.seek(0)
    return output, actions


def _warnings(report):
    return Counter(json.dumps(w, sort_keys=True) for w in report["warnings"])


def improved(before, after, baseline_words, trial_words):
    count = before["page_count"]
    if not count or len(baseline_words) != count or len(trial_words) != count:
        return False
    for report in (before, after):
        if report["page_count"] != count or report["pages_checked"] != count:
            return False
        if report["rasterized_pages"] != list(range(1, count + 1)):
            return False
        if any(s.startswith(("slide_", "page_limit")) for s in report["unverified"]):
            return False
    if before.get("schema") != after.get("schema"):
        return False
    if after.get("visual", {}).get("contrast_checked", 0) < before.get("visual", {}).get("contrast_checked", 0):
        return False
    if set(after["unverified"]) - set(before["unverified"]):
        return False
    if any(old - new for old, new in zip(baseline_words, trial_words)):
        return False
    if after["text"]["missing_tokens"] > before["text"]["missing_tokens"]:
        return False
    return _warnings(after) < _warnings(before)


def verified_copy(source, checked, owner, words, expected=()):
    """Re-render each stage and only advance from a strictly better verified copy."""
    from utils.office_export import convert_to_pdf, inspect_pdf
    _, initial, _ = checked
    if any(s.startswith(("slide_", "page_limit")) for s in initial.get("unverified", [])):
        return source, checked
    if not any(w["code"] in FIXABLE for w in initial.get("warnings", [])):
        return source, checked
    best, review = source, checked
    accepted, attempts = [], []
    reason = "no_safe_change"
    try:
        # Correct geometry before measuring the ink against the final background.
        # If moving objects regresses the layout, retry just the font adjustments.
        for stage, codes in (("layout", FIXABLE - {CONTRAST}), ("font", OVERFLOW), ("contrast", {CONTRAST})):
            report = review[1]
            if len(accepted) >= 30 or (stage == "font" and accepted):
                continue
            targets = [w for w in report["warnings"] if w["code"] in codes]
            if not targets or (stage == "font" and not any(w["code"] in OVERLAP for w in report["warnings"])):
                continue
            trial = candidate_copy(best, targets, expected, limit=30 - len(accepted))
            if trial is None:
                continue
            candidate, actions = trial
            attempt = {"stage": stage, "applied": False, "warnings_before": len(report["warnings"])}
            attempts.append(attempt)
            if expected:
                deck = Presentation(best)
                check = compare_template(candidate, (deck.slide_width, deck.slide_height), expected)
                if check["warnings"]:
                    reason = attempt["reason"] = "template_constraint"
                    continue
            pdf = convert_to_pdf(candidate, "pptx", owner)
            trial_words = []
            new, preview = inspect_pdf(pdf, candidate, "pptx", page_content=trial_words)
            attempt["warnings_after"] = len(new["warnings"])
            if not improved(report, new, words, trial_words):
                reason = attempt["reason"] = "no_verified_improvement"
                continue
            attempt["applied"] = True
            accepted.extend(actions)
            best, review, words = candidate, (pdf, new, preview), trial_words
    except Exception:
        reason = "verification_failed"
        if attempts and not attempts[-1]["applied"]:
            attempts[-1]["reason"] = reason
    finally:
        source.seek(0)
        best.seek(0)
    decision = {"applied": bool(accepted), "attempts": attempts}
    if accepted:
        decision.update(changes=accepted, before=initial["warnings"])
    else:
        decision["reason"] = reason
    review[1]["layout_adjustment"] = decision
    return best, review
