"""Read bounded design hints from sample slides, never their text, notes or data."""
from collections import Counter
from dataclasses import dataclass, field
from io import BytesIO
from posixpath import basename, dirname, join, normpath
import re

from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree
from pptx.util import Cm, Pt

from utils.powerpoint_images import add_background


@dataclass
class Sample:
    number: int
    layout: object
    kind: str = "text"
    frames: dict = field(default_factory=dict)
    fonts: dict = field(default_factory=dict)
    colors: dict = field(default_factory=dict)
    bands: list = field(default_factory=list)
    logos: list = field(default_factory=list)
    background: bytes | str | None = None
    gallery: list = field(default_factory=list)
    column_weights: list = field(default_factory=list)

    def summary(self):
        return {"number": self.number, "layout_name": self.layout.name, "kind": self.kind,
                "frames_cm": {k: [round(v/Cm(1), 2) for v in rect] for k, rect in self.frames.items()},
                "gallery_cm": [[round(v/Cm(1), 2) for v in rect] for rect in self.gallery],
                "fonts": self.fonts, "colors": self.colors, "column_weights": self.column_weights,
                "bands_cm": [[round(v/Cm(1), 2) for v in rect] for rect, _ in self.bands],
                "logos_cm": [[round(v/Cm(1), 2) for v in rect] for rect, _ in self.logos],
                "decorations": len(self.bands),
                "logos": len(self.logos), "picture_background": bool(self.background)}


def _color(fill):
    if fill is not None:
        rgb = fill.find(qn("a:srgbClr"))
        if rgb is not None and re.fullmatch("[0-9a-fA-F]{6}", rgb.get("val", "")):
            return rgb.get("val").upper()


def _box(shape, width, height):
    xfrm = shape.find("./{*}spPr/{*}xfrm")
    if xfrm is None:
        xfrm = shape.find("./{*}xfrm")
    if xfrm is None or xfrm.get("rot", "0") != "0":
        return None
    off, ext = xfrm.find("./{*}off"), xfrm.find("./{*}ext")
    if off is None or ext is None:
        return None
    x, y = int(off.get("x", -1)), int(off.get("y", -1))
    w, h = int(ext.get("cx", 0)), int(ext.get("cy", 0))
    if min(x, y) >= 0 and min(w, h) > 0 and x+w <= width+1 and y+h <= height+1:
        return x, y, w, h


def _font(shape):
    result = {}
    body = shape.find("./{*}txBody/{*}bodyPr")
    if body is not None:
        if body.get("anchor") in ("t", "ctr", "b"):
            result["anchor"] = body.get("anchor")
        for key in ("lIns", "rIns", "tIns", "bIns"):
            if key in body.attrib and 0 <= int(body.get(key)) <= Pt(72):
                result[key] = int(body.get(key))
    para = shape.find("./{*}txBody/{*}p")
    if para is None:
        return result
    props = para.find(qn("a:pPr"))
    if props is not None and props.get("algn") in ("l", "ctr", "r"):
        result["align"] = props.get("algn")
    for path in ("./{*}pPr/{*}defRPr", "./{*}r/{*}rPr"):
        node = para.find(path)
        if node is None:
            continue
        face = node.find(qn("a:latin"))
        if face is not None and 0 < len(face.get("typeface", "")) <= 80:
            result["font"] = face.get("typeface")
        size = int(node.get("sz", 0))/100
        if 8 <= size <= 90:
            result["size_pt"] = size
        if node.get("b") is not None:
            result["bold"] = node.get("b") in ("1", "true")
        rgb = _color(node.find(qn("a:solidFill")))
        if rgb:
            result["color"] = rgb
    return result


def _relationships(archive, part, parse):
    file = join(dirname(part), "_rels", basename(part)+".rels")
    if file not in archive.NameToInfo:
        return {}
    result = {}
    for rel in parse(archive.read(file)):
        if rel.get("TargetMode") == "External":
            continue
        target = normpath(join(dirname(part), rel.get("Target", ""))).lstrip("/")
        if target in archive.NameToInfo:
            result[rel.get("Id")] = target
    return result


def _read_slide(number, root, layout, links, width, height, xml_part):
    sample = Sample(number, layout)
    bg = _color(root.find("./{*}cSld/{*}bg/{*}bgPr/{*}solidFill"))
    if bg:
        sample.colors["background"] = bg
    blip = root.find("./{*}cSld/{*}bg/{*}bgPr/{*}blipFill/{*}blip")
    if blip is not None:
        sample.background = links.get(blip.get(qn("r:embed")))
    free, photos = [], []
    has_title = False
    for shape in list(root.find("./{*}cSld/{*}spTree"))[:150]:
        rect = _box(shape, width, height)
        ph = shape.find("./{*}nvSpPr/{*}nvPr/{*}ph")
        role = ph.get("type", "obj") if ph is not None else ""
        nv = shape.find("./*/{*}cNvPr")
        if nv is None or nv.get("hidden") in ("1", "true"):
            continue
        name = nv.get("name", "").lower()
        if role in ("title", "ctrTitle"):
            has_title = True
        if role == "ctrTitle":
            sample.kind = "cover"
        if shape.tag == qn("p:pic") and rect:
            image = shape.find("./{*}blipFill/{*}blip")
            path = links.get(image.get(qn("r:embed"))) if image is not None else None
            x, y, w, h = rect
            margin = y+h <= height*.23 or y >= height*.77 or x+w <= width*.18 or x >= width*.82
            if (path and margin and w <= width*.30 and h <= height*.20
                    and shape.find("./{*}blipFill/{*}srcRect") is None):
                sample.logos.append((rect, path, "logo" in name))
            elif w >= width*.2 and h >= height*.2:
                photos.append(rect)
            continue
        table = shape.find(".//"+qn("a:tbl"))
        chart = shape.find(".//"+qn("c:chart"))
        if table is not None or chart is not None:
            sample.kind = "table" if table is not None else "chart"
            if rect:
                sample.frames[sample.kind] = rect
            if table is not None:
                cols = [int(c.get("w", 0)) for c in table.findall("./{*}tblGrid/{*}gridCol")]
                if 1 <= len(cols) <= 8 and min(cols) > 0 and min(cols)/sum(cols) >= .04:
                    sample.column_weights = [round(100*c/sum(cols), 3) for c in cols]
                rows = table.findall(qn("a:tr"))
                for i, key in ((0, "header"), (1, "row"), (2, "stripe")):
                    if i < len(rows):
                        cell = rows[i].find(qn("a:tc"))
                        if cell is None:
                            continue
                        font = _font(cell)
                        if font:
                            sample.fonts[key] = font
                        color = _color(cell.find("./{*}tcPr/{*}solidFill"))
                        if color:
                            sample.colors[key] = color
            else:
                path = links.get(chart.get(qn("r:id")), "")
                if path.startswith("ppt/charts/"):
                    chart_xml = xml_part(path)
                    for key, path_to_fill in (("grid", ".//{*}majorGridlines/{*}spPr/{*}ln/{*}solidFill"),
                                              ("axis", "./{*}txPr/{*}p/{*}pPr/{*}defRPr/{*}solidFill")):
                        color = _color(chart_xml.find(path_to_fill))
                        if color:
                            sample.colors[key] = color
                    series = chart_xml.findall(".//"+qn("c:ser"))[:8]
                    palette = [_color(s.find("./{*}spPr/{*}solidFill")) or
                               _color(s.find("./{*}spPr/{*}ln/{*}solidFill")) for s in series]
                    if palette and all(palette):
                        sample.colors["chart"] = palette
            continue
        if shape.tag != qn("p:sp"):
            continue
        if not any(t.text and t.text.strip() for t in shape.iter(qn("a:t"))):
            fill = _color(shape.find("./{*}spPr/{*}solidFill"))
            geom = shape.find("./{*}spPr/{*}prstGeom")
            if rect and fill and geom is not None and geom.get("prst") == "rect":
                if rect[2] <= width*.15 or rect[3] <= height*.18:
                    sample.bands.append((rect, fill))
            continue
        if role in ("title", "ctrTitle"):
            key = "title"
        elif role == "subTitle":
            key = "subtitle"
            sample.kind = "cover"
        elif role == "sldNum" or shape.find(".//{*}fld[@type='slidenum']") is not None:
            key = "number"
        elif role == "ftr" or (rect and rect[1] >= height*.88 and rect[3] <= height*.12):
            key = "footer"
        elif role in ("obj", "body"):
            key = "body"
        elif not role and rect:
            free.append((rect, _font(shape)))
            continue
        else:
            continue
        if rect:
            sample.frames.setdefault(key, rect)
        font = _font(shape)
        if font:
            sample.fonts.setdefault(key, font)
    free.sort(key=lambda pair: pair[0][1])
    if free and not has_title:
        first, font = free[0]
        if first[1] < height*.3 or font.get("size_pt", 0) >= 26:
            sample.frames["title"], sample.fonts["title"] = free.pop(0)
            if (sample.kind == "text" and number == 1 and not photos and first[1] >= height*.20
                    and len(free) <= 1 and font.get("size_pt", 0) >= 30):
                sample.kind = "cover"
    if free and "body" not in sample.frames:
        key = "subtitle" if sample.kind == "cover" else "body"
        sample.frames[key], sample.fonts[key] = max(free, key=lambda pair: pair[0][2]*pair[0][3])
    if 2 <= len(photos) <= 6 and sample.kind == "text":
        sample.gallery = photos
        sample.kind = "gallery"
    if len(photos) == 1 and sample.kind == "text":
        sample.frames["image"] = photos[0]
        sample.kind = "image"
    return sample


def analyze_samples(archive, deck, parse):
    """Keep only sanitized style information after the source archive closes."""
    layouts = {str(item.part.partname).lstrip("/"): item for m in deck.slide_masters for item in m.slide_layouts}
    def read(path):
        return parse(archive.read(path))

    main = "ppt/presentation.xml"
    links = _relationships(archive, main, parse)
    entries = read(main).findall("./{*}sldIdLst/{*}sldId")
    samples, skipped = [], []
    for n, entry in enumerate(entries[:100], 1):
        path = links.get(entry.get(qn("r:id")), "")
        try:
            if not path.startswith("ppt/slides/"):
                raise ValueError()
            rels = _relationships(archive, path, parse)
            layout = next(layouts[t] for t in rels.values() if t in layouts)
            root = read(path)
            if root.get("show") in ("0", "false"):
                skipped.append(n)
                continue
            samples.append(_read_slide(n, root, layout, rels, deck.slide_width, deck.slide_height, read))
        except (ValueError, StopIteration, KeyError, TypeError, etree.XMLSyntaxError):
            skipped.append(n)

    budget = 16*1024**2
    cached = {}

    def raster(path):
        nonlocal budget
        if path in cached:
            return cached[path]
        cached[path] = None
        if not path.startswith("ppt/media/") or not path.lower().endswith((".png", ".jpg", ".jpeg")):
            return None
        with Image.open(BytesIO(archive.read(path)), formats=["PNG", "JPEG"]) as image:
            if image.width*image.height > 6_000_000:
                return None
            clean = image.convert("RGBA" if image.format == "PNG" else "RGB")
            clean.info.clear()
            out = BytesIO()
            clean.save(out, image.format, quality=92)
            if out.tell() <= budget:
                cached[path] = out.getvalue()
                budget -= out.tell()
            return cached[path]

    seen = Counter(key for s in samples for key in {(rect, path) for rect, path, _ in s.logos})
    for s in samples:
        logos = []
        for rect, path, named in s.logos[:4]:
            if named or seen[rect, path] > 1:
                data = raster(path)
                if data:
                    logos.append((rect, data))
        s.logos = logos
        s.bands = s.bands[:12]
        s.background = raster(s.background) if s.background else None
    deck._samples = samples
    deck._sample_info = {"total": len(entries), "skipped": skipped, "truncated": len(entries) > 100}


def describe_samples(deck):
    masters = []
    for master in deck.slide_masters:
        for rel in master.part.rels.values():
            if rel.reltype != RT.THEME or rel.is_external:
                continue
            root = etree.fromstring(rel.target_part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
            palette = {etree.QName(slot).localname: _color(slot)
                       for slot in root.findall(".//{*}clrScheme/*") if _color(slot)}
            fonts = {}
            for role in ("majorFont", "minorFont"):
                face = root.find(".//{*}"+role+"/{*}latin")
                if face is not None:
                    fonts[role] = face.get("typeface", "")[:80]
            masters.append({"fonts": fonts, "colors": palette})
    return {**getattr(deck, "_sample_info", {}), "masters": masters,
            "samples": [s.summary() for s in getattr(deck, "_samples", [])]}


def choose_sample(deck, spec, cover, style, layout):
    candidates = getattr(deck, "_samples", [])
    if spec.sample_slide is not None:
        if style.template_mode == "master":
            raise ValueError("sample_slide requires automatic template mode.")
        selected = next((s for s in candidates if s.number == spec.sample_slide), None)
        if selected is None or (spec.layout_name and selected.layout != layout):
            raise ValueError("Unknown or incompatible sample_slide. Inspect the template first.")
        return selected
    if not candidates or style.template_mode == "master" or spec.kind == "comparison":
        return None
    kind = ("cover" if cover else "gallery" if spec.images else "chart" if spec.chart else "table" if spec.table
            else "image" if spec.image else "text")
    group = [s for s in candidates if s.kind == kind and (not spec.layout_name or s.layout == layout)
             and (s.frames or s.fonts or s.bands or s.logos or s.colors or s.background or s.gallery)]
    if spec.images:
        return next((s for s in group if len(s.gallery) == len(spec.images) and not spec.gallery_columns), None)
    if not group:
        group = [s for s in candidates if s.layout == layout and s.kind == "text" and not cover]
    if not group and not spec.layout_name and kind in ("chart", "table", "image") and not spec.images:
        group = [s for s in candidates if s.kind == "text" and "body" in s.frames
                 and s.frames["body"][2] >= deck.slide_width*.55 and s.frames["body"][3] >= deck.slide_height*.35]
    if not group:
        return None
    paired = bool(spec.text or spec.bullets)
    counts = Counter((s.layout.name, tuple(sorted(s.frames.items()))) for s in group)

    def score(s):
        return (paired == ("body" in s.frames or "body" in s.fonts),
                counts[s.layout.name, tuple(sorted(s.frames.items()))], s.layout == layout,
                len(s.bands)+len(s.logos), len(s.fonts))
    return max(group, key=score)


def decorate(slide, sample, style, spec):
    if not sample:
        return
    if not style.background_color and not spec.background_image:
        if sample.background and style.sample_backgrounds:
            add_background(slide, BytesIO(sample.background))
        elif sample.colors.get("background"):
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor.from_string(sample.colors["background"])
    layers = []
    for rect, color in sample.bands:
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *rect)
        shape.name = "GenFiles template decoration"
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(color)
        shape.line.fill.background()
        shape.shadow.inherit = False
        layers.append(shape)
    if not style.logo:
        for rect, data in sample.logos:
            with Image.open(BytesIO(data)) as image:
                x, y, w, h = rect
                scale = min(w/image.width, h/image.height)
                dw, dh = round(scale*image.width), round(scale*image.height)
            shape = slide.shapes.add_picture(BytesIO(data), x+(w-dw)//2, y+(h-dh)//2, dw, dh)
            shape.name = "GenFiles template logo"
            layers.append(shape)
    # Insert behind the placeholders; newly generated content is always on top.
    for i, shape in enumerate(layers):
        slide.shapes._spTree.insert(2+i, shape._element)


def sample_text(shape, key, sample, style, *, move=True):
    if not sample:
        return
    if move and key in sample.frames:
        shape.left, shape.top, shape.width, shape.height = sample.frames[key]
    font = sample.fonts.get(key, {})
    for attr in ("anchor", "lIns", "rIns", "tIns", "bIns"):
        if attr in font:
            shape.text_frame._txBody.bodyPr.set(attr, str(font[attr]))
    heading = key == "title"
    for p in shape.text_frame.paragraphs:
        if "font" in font and not (style.font_name or (heading and style.heading_font)):
            p.font.name = font["font"]
        if "size_pt" in font:
            p.font.size = Pt(font["size_pt"])
        if "bold" in font:
            p.font.bold = font["bold"]
        if "color" in font and not (style.text_color or (heading and style.accent_color)):
            p.font.color.rgb = RGBColor.from_string(font["color"])
        if "align" in font:
            p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[font["align"]]


def visual_frame(sample, spec, paired):
    if not sample:
        return None
    role = "chart" if spec.chart else "table" if spec.table else "image" if spec.image else None
    if role is None or role not in sample.frames:
        return None
    rect = sample.frames[role]
    if paired:
        body = sample.frames.get("body")
        if not body:
            return None
        x, y, w, h = body
        a, b, c, d = rect
        if min(x+w, a+c) > max(x, a) and min(y+h, b+d) > max(y, b):
            return None
        if "visual_side" in spec.model_fields_set and ((spec.visual_side == "left") != (a < x)):
            return None
    return rect
