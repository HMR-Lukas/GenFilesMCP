from io import BytesIO
from json import dumps

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Cm, Inches, Pt

from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.file_limits import MAX_DOWNLOAD, check_image
from utils.office_export import publish_office
from utils.web_image import download_web_image


def _load_image(spec, request, url):
    stream = (download_web_image(spec.url) if spec.url else
              download_file(url, _get_bearer_token(request), spec.id))
    if isinstance(stream, dict):
        raise ValueError(stream["error"]["message"])
    check_image(stream)
    with Image.open(stream) as source:
        if source.format not in ("JPEG", "PNG") or source.getexif().get(274, 1) != 1:
            frame = ImageOps.exif_transpose(source)
            stream = BytesIO()
            frame.convert("RGBA").save(stream, "PNG")
            stream.seek(0)
            return stream, frame.size
        source.load()
        return stream, source.size


def _add_image(slide, spec, data, split):
    stream, (width, height) = data
    left = Inches(6.9 if split else 0.6)
    available = Inches(5.83 if split else 12.13)
    top = Inches(1.7)
    space = Inches(4.65 if spec.caption else 5.25)
    limit = min(available, Cm(spec.width_cm)) if spec.width_cm else available
    scale = min(limit / width, space / height)
    w, h = max(1, round(width * scale)), max(1, round(height * scale))
    offset = {"left": 0, "center": 0.5, "right": 1}[spec.alignment]
    picture = slide.shapes.add_picture(stream, left + round((available - w) * offset),
                                       top + (space - h) // 2, w, h)
    if spec.alt_text:
        picture._element.nvPicPr.cNvPr.set("descr", spec.alt_text)
    if spec.caption:
        box = slide.shapes.add_textbox(left, top + space, available, Inches(0.65))
        box.text_frame.word_wrap = True
        box.text = spec.caption
        for paragraph in box.text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.CENTER
            paragraph.font.size = Pt(13)


def generate_powerpoint(slides, file_name, request, url, enable_knowledge, knowledge_name, output_format="original", quality_check=False):
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    cache = {}
    total = 0
    for number, spec in enumerate(slides, 1):
        layout = 1 if spec.bullets else 5 if spec.image else 0
        slide = deck.slides.add_slide(deck.slide_layouts[layout])
        for shape in slide.placeholders:
            shape.width = deck.slide_width - 2 * shape.left
        slide.shapes.title.text = spec.title
        if spec.bullets:
            slide.placeholders[1].text = "\n".join(spec.bullets)
        if spec.image:
            if spec.bullets:
                slide.placeholders[1].width = Inches(6)
            key = (spec.image.id, spec.image.url)
            try:
                if key not in cache:
                    data = _load_image(spec.image, request, url)
                    total += len(data[0].getbuffer())
                    if total > MAX_DOWNLOAD:
                        raise ValueError("Embedded images exceed 32 MiB.")
                    cache[key] = data
                _add_image(slide, spec.image, cache[key], bool(spec.bullets))
            except (ValueError, OSError, SyntaxError) as error:
                reason = str(error) if isinstance(error, ValueError) else "Invalid image data."
                return dumps({"error": f"Slide {number} image: {reason}"})
    buffer = BytesIO()
    deck.save(buffer)
    buffer.seek(0)
    return publish_office(buffer, "pptx", file_name, request, url, enable_knowledge, knowledge_name, output_format, quality_check)
