"""Editable pictures, native picture placeholders and slide background fills."""
from io import BytesIO
from math import ceil

from PIL import Image, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Cm, Inches, Pt


def gallery_cells(bounds, count, columns):
    x, y, width, height = bounds
    columns = columns or (2 if count in (2, 4) else 3)
    rows = ceil(count / columns)
    gap = min(Pt(12), width // 30, height // 20)
    w = (width - gap * (columns - 1)) // columns
    h = (height - gap * (rows - 1)) // rows
    for i in range(count):
        row, col = divmod(i, columns)
        used = min(columns, count - row * columns)
        offset = (columns - used) * (w + gap) // 2
        yield x + offset + col * (w + gap), y + row * (h + gap), w, h


def _crop(size, width, height, alignment):
    """Fractions of the original pixels hidden at each edge, independent of DPI."""
    ratio = (size[0] * height) / (size[1] * width)
    horizontal = max(0, 1 - 1 / ratio)
    vertical = max(0, 1 - ratio)
    offset = {"left": 0, "center": 0.5, "right": 1}[alignment]
    return horizontal * offset, vertical / 2, horizontal * (1 - offset), vertical / 2


def picture_geometry(spec, size, bounds):
    left, top, available, space = bounds
    if min(available, space) <= 0:
        raise ValueError("Choose a larger content placeholder.")
    limit = min(available, Cm(spec.width_cm)) if spec.width_cm else available
    if spec.fit == "cover":
        w, h = limit, space
        crop = _crop(size, w, h, spec.alignment)
    else:
        scale = min(limit / size[0], space / size[1])
        w, h = max(1, round(size[0] * scale)), max(1, round(size[1] * scale))
        crop = (0, 0, 0, 0)
    offset = {"left": 0, "center": 0.5, "right": 1}[spec.alignment]
    x, y = left + round((available - w) * offset), top + (space - h) // 2
    return (x, y, w, h), crop


def add_picture(slide, spec, data, bounds, slot=None, gallery=False, style=None):
    stream, size = data
    left, top, available, space = bounds
    caption_height = Pt(29) if gallery else Inches(0.65)
    if spec.caption:
        space -= caption_height
    (x, y, w, h), crop = picture_geometry(spec, size, (left, top, available, space))
    if slot is not None:
        picture = slot.insert_picture(stream)
        if (x, y, w, h) != bounds:
            picture.left, picture.top, picture.width, picture.height = x, y, w, h
    else:
        picture = slide.shapes.add_picture(stream, x, y, w, h)
    picture.crop_left, picture.crop_top, picture.crop_right, picture.crop_bottom = crop
    if style and style.theme and style.theme.frame:
        picture.line.color.rgb = RGBColor.from_string(style.accent_color)
        picture.line.width = Pt(1.25)
    if spec.alt_text:
        picture._element.nvPicPr.cNvPr.set("descr", spec.alt_text)
    if spec.caption:
        box = slide.shapes.add_textbox(left, top + space, available, caption_height)
        frame = box.text_frame
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.margin_top = frame.margin_bottom = Pt(1)
        box.text = spec.caption
        for paragraph in frame.paragraphs:
            paragraph.alignment = PP_ALIGN.CENTER
            paragraph.font.size = Pt(16)
            if style and style.text_color:
                paragraph.font.color.rgb = RGBColor.from_string(style.text_color)
            if style and style.font_name:
                paragraph.font.name = style.font_name
    return picture


def background_stream(data, dimensions, alignment, tone):
    """Pre-fit only the background because LibreOffice ignores blipFill crop and luminance."""
    stream, size = data
    scale = min(size[0] / dimensions[0], size[1] / dimensions[1], 2400 / max(dimensions))
    target = tuple(max(1, round(d * scale)) for d in dimensions)
    if min(target) < 2:
        raise ValueError("Background image is too small for this slide format.")
    center = {"left": 0, "center": 0.5, "right": 1}[alignment]
    with Image.open(stream) as source:
        frame = ImageOps.fit(source, target, method=Image.Resampling.LANCZOS, centering=(center, .5))
        frame = frame.convert("RGBA")
    base = Image.new("RGB", target, "white")
    base.paste(frame, mask=frame.getchannel("A"))
    if tone != "original":
        tint, amount = (("#071C2C", .54) if tone == "dark" else ("white", .78))
        base = Image.blend(base, Image.new("RGB", target, tint), amount)
    result = BytesIO()
    base.save(result, "JPEG", quality=94)
    result.seek(0)
    return result


def add_background(slide, stream):
    _, rel_id = slide.part.get_or_add_image_part(stream)
    # python-pptx exposes solid backgrounds but has no public picture-fill setter.
    props = slide._element.cSld.get_or_add_bgPr()
    props.clear()
    fill = OxmlElement("a:blipFill")
    blip = OxmlElement("a:blip")
    blip.set(qn("r:embed"), rel_id)
    fill.append(blip)
    stretch = OxmlElement("a:stretch")
    stretch.append(OxmlElement("a:fillRect"))
    fill.append(stretch)
    props.append(fill)
