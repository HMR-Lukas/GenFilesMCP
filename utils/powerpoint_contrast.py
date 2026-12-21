"""Sample flat backgrounds under rendered PDF words, without storing page images."""
from collections import Counter, defaultdict
import re

from utils.powerpoint_design import luminance


def text_ink(shape):
    """Only direct, uniform paragraph colors without run-level overrides."""
    if not shape.has_text_frame or not shape.text.strip() or shape.rotation:
        return None
    xml = shape._element
    if xml.xpath("./p:txBody/a:p/*/a:rPr/*[contains(local-name(), 'Fill')] | ./p:txBody/a:p/a:fld"):
        return None
    colors = xml.xpath("./p:txBody/a:p/a:pPr/a:defRPr/a:solidFill/a:srgbClr[not(*)]/@val")
    if len(colors) != len(shape.text_frame.paragraphs) or len(set(colors)) != 1:
        return None
    return colors[0].upper() if re.fullmatch("[a-fA-F0-9]{6}", colors[0]) else None


class ContrastReview:
    def __init__(self):
        self.targets = defaultdict(dict)
        self.warnings = []
        self.checked = 0
        self.truncated = False

    def collect(self, number, shapes, page):
        width, height, words = page
        if not width or not height or len(words) > 1500:
            return
        owners = {}
        for shape in shapes:
            if not shape.has_text_frame:
                continue
            ink = text_ink(shape)
            for token in shape.text.split():
                if len(token) >= 3:
                    owners[token] = None if token in owners or not ink else (shape.shape_id, ink)
        counts = Counter(w[0] for w in words)
        for token, x, y, right, bottom in words:
            owner = owners.get(token)
            if owner and counts[token] == 1 and 0 <= x < right <= width and 0 <= y < bottom <= height:
                areas = self.targets[number].setdefault(owner, [])
                if len(areas) < 8:
                    areas.append((x/width, y/height, right/width, bottom/height))

    def measure(self, number, image):
        if number not in self.targets:
            return
        rgb = image.convert("RGB")
        for (sid, ink), areas in self.targets[number].items():
            backgrounds = set()
            for area in areas:
                box = tuple(round(n * size) for n, size in zip(area, rgb.size * 2))
                crop = rgb.crop(box)
                pixels = crop.width * crop.height
                if pixels < 24:
                    continue
                # Anti-aliased glyphs cover a minority of a word's bounding box.
                # Ignore photos, gradients and borders where no solid color dominates.
                colors = crop.getcolors(512)
                if not colors:
                    continue
                count, color = max(colors)
                if count >= pixels * .55:
                    backgrounds.add(bytes(color).hex().upper())
            if len(backgrounds) != 1:
                continue
            background = backgrounds.pop()
            a, b = luminance(ink), luminance(background)
            ratio = (max(a, b) + .05) / (min(a, b) + .05)
            self.checked += 1
            if ratio < 3:
                if len(self.warnings) >= 60:
                    self.truncated = True
                    continue
                self.warnings.append({"code": "rendered_low_contrast", "slide": number, "shape_id": sid,
                                      "foreground": ink, "background": background, "ratio": round(ratio, 2)})
