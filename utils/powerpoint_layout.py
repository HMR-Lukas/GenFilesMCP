"""Choose native slide compositions. Geometry and text measurements here are in points."""
from dataclasses import dataclass
from math import ceil
import re
from unicodedata import east_asian_width

from pptx.util import Pt


@dataclass(frozen=True)
class Plan:
    name: str
    side: str
    text_width: int = 0


def line_count(value, width, size):
    """Estimate wrapping at word boundaries, including long words and explicit breaks."""
    lines = 0
    for paragraph in value.split("\n"):
        lines += 1
        used = 0
        for word in paragraph.split():
            units = sum(1 if east_asian_width(c) in ("W", "F") else
                        .29 if c in "ilI.,!|'" else .81 if c in "MWmw" else
                        .66 if c.isupper() else .54 for c in word)
            length = units * size
            if used and used + .28 * size + length > width:
                lines += 1
                used = 0
            extra = max(0, ceil(length / width) - 1)
            lines += extra
            used += (.28 * size if used else 0) + length - extra * width
    return lines


def height(value, width, size, gap=0):
    return line_count(value, width, size) * size * 1.27 + value.count("\n") * gap


def fit(value, width, available, maximum, minimum=16, gap=0):
    for size in range(maximum, minimum - 1, -1):
        if height(value, width, size, gap) <= available:
            return size
    return minimum


def balanced(parts):
    """Keep reading order and choose the least uneven two-column break."""
    split = min(range(1, len(parts)), key=lambda i: abs(sum(parts[:i]) - sum(parts[i:])))
    return split


def columns(spec):
    parts = spec.bullets or spec.text.split("\n")
    split = balanced([height(t, 374, 20, 10) + 10 for t in parts])
    return ["\n".join(parts[:split]), "\n".join(parts[split:])]


def choices(s, ratio=None):
    """Compatible compositions in preferred order. Never infer claims from user text."""
    if s.kind == "section":
        return ["divider", "centered", "hero"]
    if s.kind == "kpi":
        if s.chart:
            return ["dashboard"]
        return ["big_number", "kpi"] if len(s.items) == 1 else ["kpi"]
    if s.kind in ("timeline", "process"):
        return (["steps", s.kind] if len(s.items) >= 5 or any(len(i.text) > 85 for i in s.items)
                else [s.kind, "steps"])
    if s.kind == "agenda":
        return ["index", "agenda"] if len(s.items) >= 5 else ["agenda", "index"]
    if s.kind == "summary":
        if len(s.items) == 3:
            return ["bento", "brief", "summary"]
        return ["brief", "summary"] if len(s.items) <= 2 else ["summary", "brief"]
    if s.kind == "comparison":
        return ["comparison", "before_after"]
    if s.items:
        return [s.kind]
    if s.images:
        if s.gallery_columns:
            return ["gallery"]
        if len(s.images) == 3:
            return ["feature", "image_strip", "gallery"] if not ratio or ratio > .95 else ["image_strip", "feature", "gallery"]
        return ["gallery"]
    if not (s.bullets or s.text):
        if s.image:
            return ["panorama", "image"] if ratio and ratio > 2 else ["image", "panorama"]
        if s.chart or s.table:
            return ["chart" if s.chart else "table"]
        return ["hero", "centered"]
    if s.image:
        return ["product", "split"] if ratio and ratio < .9 else ["split", "product"]
    if s.chart or s.table:
        if not s.chart or s.bullets or len(s.text) > 90 or "visual_side" in s.model_fields_set:
            return ["data_story"]
        return ["data_band", "data_story"] if len(s.chart.categories) > 7 else ["data_story", "data_band"]
    if s.bullets:
        if len(s.bullets) < 4:
            return ["list"]
        return ["list_columns", "list"] if len(s.bullets) > 4 else ["list", "list_columns"]
    names = ["prose"]
    if len(s.text) <= 150:
        names.insert(0, "statement")
    if len(s.title) <= 72 and len(s.text) <= 400:
        names.insert(1 if len(s.text) <= 150 else 0, "editorial")
    if s.text.count("\n") and all(t.strip() for t in s.text.split("\n")):
        names.insert(0 if len(s.text) > 250 else len(names), "columns")
    return names


def plan(s, previous=None, ratio=None, *, role=None, history=()):
    names = choices(s, ratio)
    value = s.text or "\n".join(s.bullets)
    side = s.visual_side
    if ("visual_side" not in s.model_fields_set and previous and
            previous.name in ("split", "product", "data_story", "dashboard") and not s.table):
        side = "left" if previous.side == "right" else "right"
    width = 290 if s.table else 294
    if s.image:
        width = min(534, max(295, round(830 - 340 * (ratio or 1.24))))
    elif s.chart and not s.items:
        width = 355 if len(value) > 110 or s.chart.kind in ("pie", "doughnut") else 284
    if s.composition != "auto":
        if s.composition not in names:
            raise ValueError(f"Choose a compatible composition for '{s.title}': {', '.join(names)}.")
        names = [s.composition]
    elif role:
        preferences = {
            "opening": ("hero", "statement"), "problem": ("statement", "editorial"),
            "evidence": ("data_story", "dashboard", "columns"), "context": ("editorial", "prose"),
            "recommendation": ("statement", "brief"), "decision": ("brief", "statement"),
            "ask": ("statement", "hero"), "next_steps": ("steps", "brief"),
            "recap": ("brief", "statement"), "practice": ("steps", "list_columns"),
        }.get(role, ())
        names.sort(key=lambda name: (name in history[-1:], name not in preferences, name in history[-3:]))
    elif previous and names[0] == previous.name and len(names) > 1:
        names = names[1:] + names[:1]
    for name in names:
        if name == "statement" and height(value, 784, 18, 10) > 322:
            continue
        if name in ("columns", "list_columns") and any(height(t, 374, 18, 10) > 350 for t in columns(s)):
            continue
        if name == "editorial" and height(value, 472, 18, 10) > 350:
            continue
        if name == "data_band" and height(value, 845, 18) > 52:
            continue
        return Plan(name, side, width)
    if s.composition != "auto":
        raise ValueError(f"Too much content for {s.composition}. Use composition='auto'.")
    return Plan("list" if s.bullets else "prose", side)


def _chunks(value, width, limit, gap, continuation_width=None):
    """Prefer paragraph and sentence boundaries. Never truncate even an unbroken token."""
    while height(value, width, 18, gap) > limit:
        low, high = 1, len(value)
        while high - low > 1:
            mid = (low + high) // 2
            if height(value[:mid], width, 18, gap) <= limit:
                low = mid
            else:
                high = mid
        cut = low
        for separator in (r"\n", r"(?<=[.!?])\s", r"\s"):
            matches = list(re.finditer(separator, value[:low+1]))
            if matches and matches[-1].start() >= low * .55:
                cut = matches[-1].start()
                break
        yield value[:cut]
        value = value[cut:].lstrip()
        width = continuation_width or width
    if value:
        yield value


def split_content(s):
    """Move excess narrative to following slides, keeping each visual only once."""
    if s.items:
        if s.kind in ("agenda", "roadmap", "summary", "timeline", "process") and len(s.items) > 3:
            if any(len(i.text) > 95 or len(i.label) > 38 for i in s.items):
                at = ceil(len(s.items) / 2)
                return [{"items": s.items[:at]}, {"items": s.items[at:]}]
        return [{}]
    paired = s.image or s.chart or s.table
    width = 808
    if paired:
        # Use the narrowest automatic image slot before images are downloaded.
        width = 295 if s.image else 290 if s.table else 355 if len(s.text) > 110 else 284
        width -= 10
    if s.text:
        chunks = _chunks(s.text, width, 340, 10, continuation_width=808)
        groups = [{"text": t} for t in chunks]
    elif s.bullets:
        batches = [[]]
        used = 0
        for b in s.bullets:
            for part in _chunks(b, width - 35, 324, 10) if b else [""]:
                cost = height(part, width - 35, 18, 10) + 10
                if batches[-1] and (used + cost > 346 or len(batches[-1]) >= 6):
                    batches.append([])
                    used = 0
                batches[-1].append(part)
                used += cost
        if len(batches) > 1 and not paired and all(line_count(b, width - 35, 18) == 1 for b in s.bullets):
            total = len(s.bullets)
            batches = [s.bullets[ceil(i*total/len(batches)):ceil((i+1)*total/len(batches))]
                       for i in range(len(batches))]
        groups = [{"bullets": b} for b in batches]
    else:
        return [{}]
    for extra in groups[1:]:
        extra.update(image=None, chart=None, table=None, composition="auto")
    return groups or [{}]


def gallery_regions(bounds, name):
    x, y, w, h = bounds
    gap = Pt(14)
    if name == "feature":
        wide = round(w * .60)
        return [(x, y, wide, h)] + [(x+wide+gap, y+i*((h+gap)//2), w-wide-gap, (h-gap)//2) for i in range(2)]
    if name == "image_strip":
        return [(x+i*((w+gap)//3), y+h//9, (w-2*gap)//3, h*7//9) for i in range(3)]
    return [bounds]
