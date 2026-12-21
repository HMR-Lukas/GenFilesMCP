from io import BytesIO
from json import dumps
from uuid import uuid4
from urllib.parse import urlsplit

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from utils.authorization import _get_bearer_token
from utils.download_file import download_file
from utils.design_library import load_brand, load_powerpoint_template
from utils.powerpoint_layout import columns, fit, gallery_regions, height, line_count, plan
from utils.powerpoint_models import PowerPointLayout, SlideImage, Slide
from utils.powerpoint_media import icon_data, attach_svg, media_options, provider_image
from utils.powerpoint_photo import photo_style, focus_point
from utils.powerpoint_design import legible, write_theme, luminance
from utils.powerpoint_data import add_chart, add_table, paginate
from utils.powerpoint_images import add_background, add_picture, background_stream, gallery_cells
from utils.powerpoint_template import choose_layout, template_slide
from utils.powerpoint_samples import choose_sample, sample_text
from utils.powerpoint_quality import TemplateExpectation, compare_template, template_signature
from utils.powerpoint_canvas import canvas_slide, draw_canvas
from utils.powerpoint_story import apply_story, prepare_story, record_layout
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
    frame.auto_size = MSO_AUTO_SIZE.NONE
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
    if style.theme:
        rule = style.theme.rule
        width, thickness = {"short": (77, 5), "block": (122, 10), "fine": (858, 1.5),
                            "full": (858, 4), "vertical": (6, 62)}[rule]
        bar.width, bar.height = Pt(width), Pt(thickness)
        if rule == "vertical":
            bar.left = Pt(27)
            bar.top = Pt(35 if not cover else 144)
        if cover:
            bar.fill.fore_color.rgb = RGBColor.from_string(legible(str(accent), str(ink), str(paper)))
    if style.adaptive:
        return
    if cover:
        _text(slide.shapes.title, spec.title, (0.6, 2.2, 12.13, 2), 50, paper, style.heading_font or style.font_name, True)
        subtitle_color = RGBColor.from_string(legible(str(accent), str(ink), str(paper)))
        _text(slide.placeholders[1], spec.subtitle, (0.6, 4.3, 12.13, 1.7), 24, subtitle_color, style.font_name)
    else:
        _text(slide.shapes.title, spec.title, (0.6, 0.45, 12.13, 1.2),
              35 if len(spec.title) < 48 else 28, ink, style.heading_font or style.font_name, True)


def _footer(slide, style, number, width, height, sample=None):
    if not (style.footer or style.slide_numbers):
        return
    left = width * 5 // 100
    end = width * (82 if style.logo else 95) // 100
    for value, x, w, align in ((style.footer, left, end-left-Pt(52), PP_ALIGN.LEFT),
                               (str(number) if style.slide_numbers else "", end-Pt(44), Pt(44), PP_ALIGN.RIGHT)):
        if not value:
            continue
        shape = slide.shapes.add_textbox(x, height-Pt(35), w, Pt(29))
        shape.name = "GenFiles footer" if align == PP_ALIGN.LEFT else "GenFiles slide number"
        frame = shape.text_frame
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.text = value
        para = frame.paragraphs[0]
        para.alignment = align
        para.font.name = style.font_name or "Calibri"
        para.font.size = Pt(16)
        para.font.color.rgb = RGBColor.from_string(style.text_color or "102D40")
        sample_text(shape, "number" if align == PP_ALIGN.RIGHT else "footer", sample, style)
        if align == PP_ALIGN.RIGHT:
            field = OxmlElement("a:fld")
            field.set("id", "{" + str(uuid4()).upper() + "}")
            field.set("type", "slidenum")
            node = OxmlElement("a:t")
            node.text = value
            field.append(node)
            para._p.replace(para.runs[0]._r, field)


def _body(slide, spec, style):
    visual = spec.chart or spec.table or spec.image
    data = spec.chart or spec.table
    width = 4.0 if data else 5.65
    x = 0.6 if not visual or spec.visual_side == "right" else 12.73 - width
    shape = slide.placeholders[1] if spec.bullets else slide.shapes.add_textbox(0, 0, 0, 0)
    size = 24 if spec.text and len(spec.text) < 140 else 21 if data else 22
    _text(shape, spec.text or "\n".join(spec.bullets), (x, 1.7, width if visual else 12.13, 5.15),
          size, RGBColor.from_string(style.text_color or "102D40"), style.font_name)
    for para in shape.text_frame.paragraphs:
        para.space_after = Pt(13)
        para.space_before = Pt(0)
    if visual:
        visual_width = 7.5 if data else 5.93
        left = 12.63 - visual_width if spec.visual_side == "right" else .7
        return Inches(left), Inches(1.7), Inches(visual_width), Inches(5.2)


def _compose(slide, spec, style, layout, cover):
    """Render the planned typography and return separate content and visual regions."""
    name = layout.name
    slide._element.cSld.set("name", "GenFiles " + name)
    title = slide.shapes.title
    ink = RGBColor.from_string(style.text_color or "102D40")
    paper = RGBColor.from_string(style.background_color or "FFFFFF")
    accent = RGBColor.from_string(style.accent_color or "087B73")
    bar = next(s for s in slide.shapes if s.name == "GenFiles accent")

    def box(shape, value, rect, maximum, color=ink, bold=False, center=False,
            middle=False, gap=0, minimum=18, bullet=False):
        x, y, w, h = rect
        width = w - (35 if bullet else 0)
        size = fit(value, width, h, maximum, minimum, gap)
        if height(value, width, size, gap) > h + 2:
            raise ValueError(f"Shorten the text on '{spec.title}' or use automatic pagination.")
        _text(shape, value, tuple(p/72 for p in rect), size, color, (style.heading_font if shape == title else None) or style.font_name, bold)
        frame = shape.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        if shape == title:
            # Keep the original placeholder position for edits while aligning visible text.
            shape.left = Inches(.6)
            frame.margin_left = Pt(x) - shape.left
            shape.width = Pt(w) + frame.margin_left
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE if middle else MSO_ANCHOR.TOP
        for i, para in enumerate(frame.paragraphs):
            para.space_before = Pt(gap if i else 0)
            para.space_after = Pt(0)
            para.line_spacing = 1.0
            if center:
                para.alignment = PP_ALIGN.CENTER
            if bullet:
                props = para._p.get_or_add_pPr()
                props.set("marL", str(Pt(26)))
                props.set("indent", str(-Pt(23)))
                props.insert_element_before(OxmlElement("a:buChar"), "a:tabLst", "a:defRPr", "a:extLst")
                props.find(qn("a:buChar")).set("char", "\u2022")

    def body(value, rect, maximum, **options):
        shape = slide.placeholders[1] if spec.bullets and not slide.placeholders[1].text else slide.shapes.add_textbox(0, 0, 0, 0)
        gap = style.theme.gap if style.theme else 10
        if height(value, rect[2] - 35, 18, gap) > rect[3]:
            gap = 10
        box(shape, value, rect, maximum, bullet=bool(spec.bullets), gap=gap, **options)

    def region(*values):
        return tuple(Pt(n) for n in values)

    if cover:
        center = name == "centered" or (name == "hero" and spec.composition == "auto"
                                       and style.preset in ("luxury", "academic"))
        y = 222 if name == "divider" else 140
        if not spec.subtitle:
            y = 160
        if center:
            bar.left = (Inches(13.333)-bar.width)//2
        if style.theme and style.theme.rule == "vertical":
            if center:
                bar.width, bar.height, bar.left = Pt(65), Pt(6), Pt(447)
                bar.top = Pt(y-18)
            else:
                bar.top = Pt(y)
        else:
            bar.top = Pt(y-18)
        if style.theme and style.theme.rule == "block" and not center:
            bar.left, bar.top, bar.width, bar.height = 0, 0, Pt(21), Pt(540)
        title_h = 165 if spec.subtitle else 230
        if spec.subtitle:
            points = fit(spec.title, 858, title_h, 58 if name == "divider" else 50)
            title_h = min(title_h, round(height(spec.title, 858, points)) + 15)
        box(title, spec.title, (50, y, 858, title_h), 58 if name == "divider" else 50,
            paper, True, center, not spec.subtitle, minimum=16)
        if spec.subtitle:
            subtitle_color = RGBColor.from_string(legible(str(accent), str(ink), str(paper)))
            box(slide.placeholders[1], spec.subtitle, (50, y+title_h+2, 858, 492-y-title_h),
                25, subtitle_color, center=center, minimum=14)
        return [], None

    value = spec.text or "\n".join(spec.bullets)
    full = region(50, 123, 859, 373)
    visual = full
    regions = [full]
    if name == "editorial":
        box(title, spec.title, (50, 116, 324, 348), 40, ink, True, middle=True)
        body(value, (407, 116, 500, 356), 26, middle=True)
        bar.top = Pt(94)
        bar.width = min(bar.width, Pt(324))
        if style.theme and style.theme.rule == "vertical":
            bar.left, bar.height, bar.width = Pt(50), Pt(5), Pt(90)
        return regions, visual
    size = 36 if line_count(spec.title, 852, 36) == 1 else 30
    box(title, spec.title, (50, 32, 859, 84), size, ink, True, minimum=14)
    if name in ("columns", "list_columns"):
        content = columns(spec)
        width = 377 if spec.bullets else 412
        size = min(fit(t, width, 363, 29, 18, 10) for t in content)
        tallest = max(height(t, width, size, 10) for t in content)
        offset = round((363 - tallest) * .38)
        for i, text in enumerate(content):
            body(text, (50 + i*443, 125+offset, 412, 367-offset), size)
    elif name == "statement":
        body(value, (88, 136, 784, 322), 42, bold=True, middle=True)
    elif name in ("list", "prose"):
        body(value, (50, 124, 859, 368), 30 if len(value) < 225 else 24, middle=len(value) < 350)
    elif name == "data_band":
        body(value, (50, 118, 859, 55), 23, bold=True)
        visual = region(50, 185, 859, 309)
    elif name in ("product", "split", "data_story", "dashboard"):
        tw = layout.text_width
        vw = 830 - tw
        tx, vx = (50, 909-vw) if layout.side == "right" else (909-tw, 50)
        visual = region(vx, 123, vw, 373)
        if name == "dashboard":
            regions = [region(tx, 123, tw, 373)]
        else:
            body(value, (tx, 123, tw, 373), 31 if name == "product" else 25,
                 middle=True, bold=name == "product" and len(value) < 120)
            if name == "product" and not spec.image.caption:
                visual = region(vx, 117, vw, 384)
    elif name == "panorama":
        visual = region(0, 119, 959, 380)
    elif spec.images:
        regions = gallery_regions(full, name)
    return regions if spec.items or spec.images else [visual], visual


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
                        output_format="original", quality_check=False, layout=None, repair_layout=True, story=None):
    layout = layout or PowerPointLayout(preset="classic")
    if sum(len(s.elements) for s in slides) > 1000:
        return dumps({"error": "Use up to 1000 canvas elements per presentation."})
    if sum(e.type in ("chart", "table") for s in slides for e in s.elements) > 100:
        return dumps({"error": "Use up to 100 canvas charts and tables per presentation."})
    brand, logo = load_brand(layout.brand_name, request, url)
    style = layout.resolved(brand)
    if style.uses_template:
        deck = load_powerpoint_template(style, request, url)
    else:
        if any(s.sample_slide for s in slides):
            raise ValueError("sample_slide requires a template.")
        if any(s.layout_name for s in slides):
            raise ValueError("layout_name requires a template.")
        deck = Presentation()
        deck.slide_width = Inches(13.333)
        write_theme(deck, style)
    try:
        if story:
            slides = prepare_story(slides, story)
        elif any(s.takeaway or s.story_role for s in slides):
            raise ValueError("Use takeaway and story_role with story or set title directly.")
        origins = []
        pages = paginate(slides, style, deck, origins=origins)
        narrative = apply_story(pages, origins, story) if story else None
        expected = append_slides(deck, pages, style, request, url, quality_check, logo, narrative)
    except ValueError as exc:
        return dumps({"error": str(exc)})
    buffer = BytesIO()
    deck.save(buffer)
    buffer.seek(0)
    options = {}
    if quality_check and narrative:
        options["story_report"] = narrative
    if quality_check and repair_layout:
        options["pptx_repair"] = expected
    if expected:
        dimensions = deck.slide_width, deck.slide_height
        options["template_check"] = compare_template(buffer, dimensions, expected)
    return publish_office(buffer, "pptx", file_name, request, url, enable_knowledge, knowledge_name,
                          output_format, quality_check, **options)


def append_slides(deck, slides, style, request, url, quality_check=False, brand_logo=None, narrative=None):
    cache, backgrounds, focal, vectors, credits = {}, {}, {}, {}, {}
    sources = {}
    total = 0
    original_style = style
    if brand_logo and not style.logo:
        style = style.model_copy(update={"logo": SlideImage(id="brand", alt_text="Logo")})
        total = len(brand_logo)
        with Image.open(BytesIO(brand_logo)) as logo:
            cached_logo = BytesIO(brand_logo), logo.size
    else:
        cached_logo = None

    def key_for(image):
        return (image.id, image.url, image.search, image.prompt, getattr(image, "icon", None),
                getattr(image, "icon_color", None), image is style.logo and style.photo_style != "original")

    all_media = [img for s in slides for img in (s.background_image, s.image, *s.images, *s.canvas_images()) if img]
    if len({im.prompt for im in all_media if im.prompt}) > 4 or len({im.search for im in all_media if im.search}) > 12:
        raise ValueError("Use at most four distinct generation prompts and twelve photo searches per request.")

    if any(img.prompt or img.search for img in all_media):
        available = media_options()
        if any(img.prompt for img in all_media) and not available["image_generation"]:
            raise ValueError("Image generation is disabled. Supply an image ID or public HTTPS URL.")
        if any(img.search for img in all_media) and available["photo_provider"] == "off":
            raise ValueError("Photo search is disabled. Supply an image ID or public HTTPS URL.")

    def load(image):
        nonlocal total
        key = key_for(image)
        if key not in cache:
            if getattr(image, "icon", None):
                color = image.icon_color or legible(style.accent_color or "087B73",
                                                    style.background_color or "FFFFFF", style.text_color)
                stream, vectors[key] = icon_data(image.icon, color)
                size = (384, 384)
                credits[key] = "Feather Icons (MIT) https://feathericons.com"
            else:
                if image.search or image.prompt:
                    stream, credits[key] = provider_image(image)
                    check_image(stream)
                    with Image.open(stream) as photo:
                        size = photo.size
                else:
                    stream, size = _load_image(image, request, url)
                    if image.url:
                        parts = urlsplit(image.url)
                        credits[key] = "https://" + parts.hostname + parts.path
                if image is not style.logo:
                    stream = photo_style(stream, style.photo_style)
            total += len(stream.getbuffer())
            if total > MAX_DOWNLOAD:
                raise ValueError("Embedded images exceed 32 MiB.")
            cache[key] = stream, size
        return cache[key]

    def focus(image):
        if image.focus or not image.smart_crop or "alignment" in image.model_fields_set:
            return image.focus
        if hasattr(image, "fit") and image.fit != "cover" and image.shape != "circle":
            return None
        key = key_for(image)
        if key not in focal:
            focal[key] = focus_point(load(image)[0])
        return focal[key]

    dimensions = deck.slide_width, deck.slide_height
    expected = []
    previous = None
    history = []
    links = []
    start_index = len(deck.slides)
    for number, spec in enumerate(slides, len(deck.slides) + 1):
        layout = None
        canvas = spec.kind == "canvas"
        if canvas:
            previous = None
        elif style.uses_template or not style.adaptive:
            if spec.composition != "auto" or (spec.items and spec.chart):
                raise ValueError("Custom compositions and KPI dashboards require adaptive layout without a template.")
        else:
            image = spec.image or (spec.images[0] if spec.images else None)
            ratio = None
            if image:
                try:
                    width, height_px = load(image)[1]
                    ratio = width / height_px
                except (ValueError, OSError, SyntaxError) as error:
                    reason = str(error) if isinstance(error, ValueError) else "Invalid image data."
                    raise ValueError(f"Slide {number} image (picture 1): {reason}") from None
            if narrative:
                role = narrative["slides"][number-1]["role"]
                layout = plan(spec, previous, ratio, role=role, history=history)
                history.append(layout.name)
                previous = layout
            else:
                previous = layout = plan(spec, previous, ratio)
        cover = not (spec.text or spec.bullets or spec.image or spec.images or spec.table or spec.chart or spec.items)
        slots = []
        sample = None
        if canvas:
            cover = False
            slide = canvas_slide(deck, spec, style)
            if style.uses_template and quality_check:
                expected.append(TemplateExpectation(template_signature(slide.slide_layout), spec.layout_name))
        elif style.uses_template:
            chosen = choose_layout(deck, spec, cover)
            sample = choose_sample(deck, spec, cover, style, chosen)
            if sample:
                chosen = sample.layout
            fallbacks = []
            if quality_check:
                expected.append(TemplateExpectation(template_signature(chosen), spec.layout_name, fallbacks,
                                                    sample_number=sample.number if sample else None))
            slide, regions, slots = template_slide(deck, spec, cover, style, chosen, fallbacks, sample)
            bounds = regions[0]
            if style.background_color:
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = RGBColor.from_string(style.background_color.upper())
        else:
            index = 0 if cover else 1 if spec.bullets else 5
            slide = deck.slides.add_slide(deck.slide_layouts[index])
            page_style = style
            if cover and style.preset == "dark":
                page_style = style.model_copy(update={"background_color": style.text_color, "text_color": style.background_color})
            _style_slide(slide, spec, cover, page_style)
            bounds = (Inches(0.7), Inches(1.7), Inches(11.93), Inches(5.2))
            if layout:
                regions, bounds = _compose(slide, spec, page_style, layout, cover)
            else:
                if spec.bullets or spec.text:
                    bounds = _body(slide, spec, style) or bounds
                regions = [bounds]
        if narrative:
            name = "canvas" if canvas else layout.name if layout else slide.slide_layout.name
            record_layout(narrative, number-1, name)
        if spec.items:
            start = len(slide.shapes)
            section_style = style
            if sample:
                title_hint = sample.fonts.get("title", {})
                body_hint = sample.fonts.get("body", {})
                section_style = style.model_copy(update={
                    "heading_font": style.heading_font or style.font_name or title_hint.get("font"),
                    "font_name": style.font_name or body_hint.get("font"),
                    "text_color": style.text_color or body_hint.get("color"),
                    "accent_color": style.accent_color or title_hint.get("color"),
                    "background_color": style.background_color or sample.colors.get("background")})
            add_section_content(slide, spec, regions, section_style, layout.name if layout else None, links=links)
            if expected:
                expected[-1].regions = regions
                expected[-1].content_ids = {s.shape_id for i, s in enumerate(slide.shapes) if i >= start}
        if spec.notes:
            slide.notes_slide.notes_text_frame.text = spec.notes
        if spec.table:
            table = spec.table
            if sample:
                table = table.model_copy(update={
                    "header_color": table.header_color or style.accent_color or sample.colors.get("header"),
                    "stripe_color": table.stripe_color or sample.colors.get("stripe")})
            add_table(slide, table, bounds, style, sample)
        if spec.chart:
            chart_style = style
            if sample and sample.colors.get("chart") and not (style.chart_colors or style.accent_color):
                chart_style = style.model_copy(update={"chart_colors": sample.colors["chart"]})
            add_chart(slide, spec.chart, bounds, chart_style, sample)
        w, h = deck.slide_width, deck.slide_height
        if not cover:
            footer_style = style
            if sample and "number" in sample.frames and "slide_numbers" not in style.model_fields_set:
                footer_style = style.model_copy(update={"slide_numbers": True})
            _footer(slide, footer_style, number, w, h, sample)
        logo_bounds = (w * 84 // 100, h * 93 // 100, w * 13 // 100, h // 18)
        if sample and sample.logos:
            logo_bounds = sample.logos[0][0]
        images = [spec.image] if spec.image else spec.images
        if spec.images and len(regions) == 1:
            regions = list(gallery_cells(bounds, len(images), spec.gallery_columns))
        role = "background"
        try:
            if spec.background_image:
                bg = spec.background_image
                tone = bg.tone
                text = "102D40"
                if tone == "auto":
                    if not style.uses_template and not canvas:
                        text = (page_style.background_color or "FFFFFF") if cover else (style.text_color or "102D40")
                    tone = "original" if style.uses_template else "dark" if luminance(text) > .35 else "light"
                foreground = text if bg.tone == "auto" and not style.uses_template else None
                key = (key_for(bg), bg.alignment, tone, focus(bg), bg.gradient, bg.opacity, foreground)
                if key not in backgrounds:
                    prepared = background_stream(load(bg), dimensions, bg.alignment, tone, focus(bg),
                                                 bg.gradient, bg.opacity, foreground)
                    total += len(prepared.getbuffer())
                    if total > MAX_DOWNLOAD:
                        raise ValueError("Images and prepared backgrounds exceed 32 MiB.")
                    backgrounds[key] = prepared
                add_background(slide, backgrounds[key])
            def place_image(image, area, slot=None):
                picture = add_picture(slide, image, load(image), area, slot, bool(spec.images), style, focus(image))
                if image.icon:
                    attach_svg(slide, picture, vectors[key_for(image)])
                    if not image.alt_text:
                        picture._element.nvPicPr.cNvPr.set("descr", image.icon)
                return picture

            if canvas:
                role = "canvas"
                draw_canvas(slide, spec, dimensions, style, place_image)
            for i, image in enumerate(images):
                role = f"picture {i + 1}"
                picture = place_image(image, regions[i], slots[i] if slots else None)
                if expected:
                    expected[-1].pictures[picture.shape_id] = (regions[i], picture.is_placeholder)
            refs = []
            for item in (spec.background_image, *images, *spec.canvas_images()):
                if not item:
                    continue
                credit = credits.get(key_for(item), "")
                if item.credit:
                    credit = item.credit + (" · " + credit if credit else "")
                if credit and credit not in refs:
                    refs.append(credit)
                    sources.setdefault(credit, []).append(number)
            if refs:
                slide.notes_slide.notes_text_frame.text = "\n\n".join(filter(None, (spec.notes, "\n".join(refs))))
            if style.logo:
                role = "logo"
                badge = add_picture(slide, style.logo, cached_logo or load(style.logo), logo_bounds)
                if cached_logo:
                    badge.name = "GenFiles brand logo"
        except (ValueError, OSError, SyntaxError) as error:
            reason = str(error) if isinstance(error, ValueError) else "Invalid image data."
            raise ValueError(f"Slide {number} image ({role}): {reason}") from None
    # Resolve forward references only after all destination slides exist.
    for shape, target in links:
        shape.click_action.target_slide = deck.slides[start_index + target - 1]
    if style.image_credits and sources:
        entries = [f"{', '.join(map(str, pages))}   {credit}" for credit, pages in sources.items()]
        extra = []
        batch = 5 if all(len(entry) < 80 for entry in entries) else 4
        for i in range(0, len(entries), batch):
            group = entries[i:i+batch]
            if any(len(entry) > 400 for entry in group):
                raise ValueError("Shorten source URLs or omit image_credits to keep credits in notes only.")
            extra.append(Slide(title=style.credits_title, bullets=group, composition="list" if style.adaptive and not style.uses_template else "auto"))
        extra = paginate(extra, style)
        if len(deck.slides) + len(extra) > 100:
            raise ValueError("Image credits exceed the 100-slide limit.")
        expected.extend(append_slides(deck, extra, original_style.model_copy(update={"image_credits": False}),
                                      request, url, quality_check, brand_logo))
    return expected
