from io import BytesIO
from json import dumps

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.design_library import load_powerpoint_template
from utils.powerpoint_models import PowerPointLayout
from utils.powerpoint_images import add_background, add_picture, background_stream, gallery_cells
from utils.powerpoint_template import choose_layout, template_slide
from utils.powerpoint_quality import TemplateExpectation, compare_template, template_signature
from utils.powerpoint_sections import add_section_content
from utils.file_limits import MAX_DOWNLOAD, check_image
from utils.office_export import publish_office
from utils.web_image import download_web_image

INK = RGBColor.from_string("102D40")
TEAL = RGBColor.from_string("49D5BD")
WHITE = RGBColor.from_string("FFFFFF")


def _text(shape, text, bounds, size, color, font, bold=False):
    shape.left, shape.top, shape.width, shape.height = map(Inches, bounds)
    frame = shape.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.text = text
    for p in frame.paragraphs:
        p.alignment = PP_ALIGN.LEFT
        p.font.name = font or "Calibri"
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color


def _style_slide(slide, spec, cover, style):
    ink = RGBColor.from_string(style.text_color.upper()) if style.text_color else INK
    accent = RGBColor.from_string(style.accent_color.upper()) if style.accent_color else TEAL
    paper = RGBColor.from_string(style.background_color.upper()) if style.background_color else WHITE
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = ink if cover else paper
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.9 if cover else 0.3),
                                 Inches(1.05), Inches(0.07))
    bar.name = "GenFiles accent"
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent
    bar.line.fill.background()
    if cover:
        _text(slide.shapes.title, spec.title, (0.6, 2.2, 12.13, 2), 46, paper, style.font_name, True)
        _text(slide.placeholders[1], spec.subtitle, (0.6, 4.3, 12.13, 1.7), 24, accent, style.font_name)
    else:
        _text(slide.shapes.title, spec.title, (0.6, 0.45, 12.13, 1.2),
              32 if len(spec.title) < 50 else 26, ink, style.font_name, True)
        if spec.bullets:
            _text(slide.placeholders[1], "\n".join(spec.bullets),
                  (0.6, 1.7, 6 if spec.image else 12.13, 5.3), 22, ink, style.font_name)


def _add_table(slide, spec, bounds, style):
    rows = [spec.headers, *spec.rows]
    x, y, w, h = bounds
    table = slide.shapes.add_table(len(rows), len(spec.headers), x, y, w, min(h, Inches(0.72 * len(rows)))).table
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            if not style.uses_template or style.accent_color:
                cell.fill.solid()
                header = RGBColor.from_string(style.accent_color.upper()) if style.accent_color else INK
                cell.fill.fore_color.rgb = header if not i else WHITE if i % 2 else RGBColor.from_string("E6F3F4")
            cell.text = str(value) if isinstance(value, str) else format(value, ".15g")
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(16)
                p.font.bold = not i
                if style.font_name:
                    p.font.name = style.font_name
                if not style.uses_template or style.accent_color:
                    p.font.color.rgb = WHITE if not i else INK


def _add_chart(slide, spec, bounds):
    kinds = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "line": XL_CHART_TYPE.LINE_MARKERS}
    data = CategoryChartData()
    data.categories = spec.categories
    for series in spec.series:
        data.add_series(series.name, series.values)
    chart = slide.shapes.add_chart(kinds[spec.kind], *bounds, data).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False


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


def generate_powerpoint(slides, file_name, request, url, enable_knowledge, knowledge_name,
                        output_format="original", quality_check=False, layout=None, repair_layout=True):
    style = layout or PowerPointLayout()
    if style.uses_template:
        deck = load_powerpoint_template(style, request, url)
    else:
        if any(s.layout_name for s in slides):
            raise ValueError("layout_name requires a template.")
        deck = Presentation()
        deck.slide_width = Inches(13.333)
    try:
        expected = append_slides(deck, slides, style, request, url, quality_check)
    except ValueError as exc:
        return dumps({"error": str(exc)})
    buffer = BytesIO()
    deck.save(buffer)
    buffer.seek(0)
    options = {}
    if quality_check and repair_layout:
        options["pptx_repair"] = expected
    if expected:
        dimensions = deck.slide_width, deck.slide_height
        options["template_check"] = compare_template(buffer, dimensions, expected)
    return publish_office(buffer, "pptx", file_name, request, url, enable_knowledge, knowledge_name,
                          output_format, quality_check, **options)


def append_slides(deck, slides, style, request, url, quality_check=False):
    cache = {}
    backgrounds = {}
    total = 0

    def load(image):
        nonlocal total
        key = image.id, image.url
        if key not in cache:
            data = _load_image(image, request, url)
            total += len(data[0].getbuffer())
            if total > MAX_DOWNLOAD:
                raise ValueError("Embedded images exceed 32 MiB.")
            cache[key] = data
        return cache[key]

    dimensions = deck.slide_width, deck.slide_height
    expected = []
    for number, spec in enumerate(slides, len(deck.slides) + 1):
        cover = not (spec.bullets or spec.image or spec.images or spec.table or spec.chart or spec.items)
        slots = []
        if style.uses_template:
            chosen = choose_layout(deck, spec, cover)
            fallbacks = []
            if quality_check:
                expected.append(TemplateExpectation(template_signature(chosen), spec.layout_name, fallbacks))
            slide, regions, slots = template_slide(deck, spec, cover, style, chosen, fallbacks)
            bounds = regions[0]
            if style.background_color:
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = RGBColor.from_string(style.background_color.upper())
        else:
            index = 0 if cover else 1 if spec.bullets else 5
            slide = deck.slides.add_slide(deck.slide_layouts[index])
            _style_slide(slide, spec, cover, style)
            bounds = (Inches(0.7), Inches(1.7), Inches(11.93), Inches(5.2))
            if spec.image and spec.bullets:
                bounds = (Inches(6.9), Inches(1.7), Inches(5.83), Inches(5.25))
            regions = [bounds]
        if spec.items:
            start = len(slide.shapes)
            add_section_content(slide, spec, regions, style)
            if expected:
                expected[-1].regions = regions
                expected[-1].content_ids = {s.shape_id for i, s in enumerate(slide.shapes) if i >= start}
        if spec.notes:
            slide.notes_slide.notes_text_frame.text = spec.notes
        if spec.table:
            _add_table(slide, spec.table, bounds, style)
        if spec.chart:
            _add_chart(slide, spec.chart, bounds)
        w, h = deck.slide_width, deck.slide_height
        logo_bounds = (w * 84 // 100, h * 93 // 100, w * 13 // 100, h // 18)
        images = [spec.image] if spec.image else spec.images
        if spec.images and len(regions) == 1:
            regions = list(gallery_cells(bounds, len(images), spec.gallery_columns))
        role = "background"
        try:
            if spec.background_image:
                bg = spec.background_image
                tone = bg.tone
                if tone == "auto":
                    tone = "original" if style.uses_template else "dark" if cover else "light"
                key = (bg.id, bg.url, bg.alignment, tone)
                if key not in backgrounds:
                    prepared = background_stream(load(bg), dimensions, bg.alignment, tone)
                    total += len(prepared.getbuffer())
                    if total > MAX_DOWNLOAD:
                        raise ValueError("Images and prepared backgrounds exceed 32 MiB.")
                    backgrounds[key] = prepared
                add_background(slide, backgrounds[key])
            for i, image in enumerate(images):
                role = f"picture {i + 1}"
                slot = slots[i] if slots else None
                picture = add_picture(slide, image, load(image), regions[i], slot, bool(spec.images))
                if expected:
                    expected[-1].pictures[picture.shape_id] = (regions[i], picture.is_placeholder)
            if style.logo:
                role = "logo"
                add_picture(slide, style.logo, load(style.logo), logo_bounds)
        except (ValueError, OSError, SyntaxError) as error:
            reason = str(error) if isinstance(error, ValueError) else "Invalid image data."
            raise ValueError(f"Slide {number} image ({role}): {reason}") from None
    return expected
