"""Word page geometry, reusable styles, headers, footers and navigation fields."""

from copy import deepcopy
from io import BytesIO
import re

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

from utils.word_design import Margins


PAPER_CM = {"A3": (29.7, 42), "A4": (21, 29.7), "A5": (14.8, 21),
            "Letter": (21.59, 27.94), "Legal": (21.59, 35.56)}


def rgb(value):
    return RGBColor.from_string(value.lstrip("#").upper())


def set_cell_fill(cell, color):
    props = cell._tc.get_or_add_tcPr()
    shading = props.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        props.insert_element_before(shading, "w:noWrap", "w:tcMar", "w:textDirection", "w:vAlign")
    shading.attrib.clear()
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:fill"), str(rgb(color)))


def _copy_band(source, destination):
    target = destination._element
    target.clear()
    for child in source._element:
        clone = deepcopy(child)
        for node in clone.iter():
            for key in ("r:embed", "r:id", "r:link"):
                attr = qn(key)
                if attr not in node.attrib:
                    continue
                rel = source.part.rels[node.get(attr)]
                if rel.reltype == RT.IMAGE and not rel.is_external:
                    image_id, _ = destination.part.get_or_add_image(BytesIO(rel.target_part.blob))
                    node.set(attr, image_id)
                elif rel.reltype == RT.HYPERLINK and rel.is_external:
                    node.set(attr, destination.part.relate_to(rel.target_ref, RT.HYPERLINK, is_external=True))
                else:
                    raise ValueError("Unsupported linked object in template header or footer.")
        target.append(clone)


def _sample_formats(doc, reference):
    """Use only visual properties from the first text example of each supported style."""
    wanted = {"Normal", "Title", "Subtitle", "Caption", *(f"Heading {i}" for i in range(1, 7))}
    for paragraph in reference.paragraphs:
        name = paragraph.style.name if paragraph.style else None
        if name not in wanted or not paragraph.text.strip():
            continue
        wanted.remove(name)
        style = doc.styles[name].element
        props = paragraph._p.pPr
        if props is not None:
            _copy_properties(props, style.get_or_add_pPr(),
                             "spacing ind jc tabs pBdr shd keepNext keepLines")
        # Do not turn a single emphasized word into a document-wide setting.
        runs = [r for r in paragraph.runs if r.text.strip()]
        if runs and all(r._r.rPr is not None for r in runs):
            _copy_properties(runs[0]._r.rPr, style.get_or_add_rPr(),
                             "rFonts sz szCs color b i u caps smallCaps spacing",
                             [r._r.rPr for r in runs[1:]])


def _copy_properties(source, target, names, others=()):
    for name in names.split():
        tag = qn("w:" + name)
        value = source.find(tag)
        if value is None or any(other.find(tag) is None or other.find(tag).attrib != value.attrib
                                for other in others):
            continue
        previous = target.find(tag)
        if previous is not None:
            target.replace(previous, deepcopy(value))
        else:
            target.append(deepcopy(value))


def import_design(doc, source):
    """Import design only. Never copy the reference body, comments or document properties."""
    reference = Document(source)
    original = reference.sections[-1]
    section = doc.sections[0]
    for attr in ("orientation", "page_width", "page_height", "top_margin", "bottom_margin",
                 "left_margin", "right_margin", "header_distance", "footer_distance"):
        if (value := getattr(original, attr)) is not None:
            setattr(section, attr, value)
    styles = doc.styles.element
    # Localized Word installations can use different IDs for the same style name.
    def key(style):
        name = style.find(qn("w:name"))
        return style.get(qn("w:type")), name.get(qn("w:val"), "").casefold() if name is not None else ""

    originals = reference.styles.element.findall(qn("w:style"))
    ids = {style.get(qn("w:styleId")) for style in originals}
    names = {key(style) for style in originals if key(style)[1]}
    for previous in styles.findall(qn("w:style")):
        if previous.get(qn("w:styleId")) in ids or key(previous) in names:
            styles.remove(previous)
    for style in originals:
        styles.append(deepcopy(style))
    for tag in ("w:docDefaults", "w:latentStyles"):
        old, new = styles.find(qn(tag)), reference.styles.element.find(qn(tag))
        if old is not None and new is not None:
            styles.replace(old, deepcopy(new))
    for rel in reference.part.rels.values():
        if rel.reltype == RT.THEME and not rel.is_external:
            doc.part.part_related_by(RT.THEME)._blob = rel.target_part.blob
    section.gutter = original.gutter
    for name in ("pgBorders", "vAlign", "textDirection", "docGrid"):
        node = original._sectPr.find(qn("w:" + name))
        if node is None:
            continue
        old = section._sectPr.find(node.tag)
        if old is not None:
            section._sectPr.remove(old)
        before = {"pgBorders": ("w:cols", "w:docGrid"), "vAlign": ("w:textDirection", "w:docGrid"),
                  "textDirection": ("w:docGrid",), "docGrid": ()}
        section._sectPr.insert_element_before(deepcopy(node), *before[name])
    background = reference._element.find(qn("w:background"))
    if background is not None and background.get(qn("w:color")):
        doc._element.insert(0, OxmlElement("w:background", attrs=dict(background.attrib)))
    for setting in ("mirrorMargins", "displayBackgroundShape", "gutterAtTop"):
        flag = reference.settings.element.find(qn("w:" + setting))
        if flag is not None and doc.settings.element.find(flag.tag) is None:
            doc.settings.element.append(deepcopy(flag))
    doc.settings.odd_and_even_pages_header_footer = reference.settings.odd_and_even_pages_header_footer
    _sample_formats(doc, reference)
    return reference


def import_bands(reference, section, layout):
    original = reference.sections[-1]
    section.different_first_page_header_footer = original.different_first_page_header_footer
    prefixes = [""]
    if original.different_first_page_header_footer:
        prefixes.append("first_page_")
    if reference.settings.odd_and_even_pages_header_footer:
        prefixes.append("even_page_")
    for kind in ("header", "footer"):
        for prefix in prefixes:
            name = prefix + kind
            destination = getattr(section, name)
            if getattr(layout, kind) is None:
                # A linked band inherits the nearest preceding definition.
                for part in reversed(list(reference.sections)):
                    source = getattr(part, name)
                    if not source.is_linked_to_previous:
                        _copy_band(source, destination)
                        break


def text_width(section, columns=1):
    width = section.page_width.cm - section.left_margin.cm - section.right_margin.cm
    if columns == 2:
        cols = section._sectPr.find(qn("w:cols"))
        gap = int(cols.get(qn("w:space"), "720")) if cols is not None else 720
        width = (width - Twips(gap).cm) / 2
    return width


def configure_page(section, layout, columns):
    size = PAPER_CM.get(layout.paper_size, (section.page_width.cm, section.page_height.cm))
    landscape = (layout.orientation == "landscape" if layout.orientation
                 else section.orientation == WD_ORIENT.LANDSCAPE)
    width, height = sorted(size, reverse=landscape)
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = Cm(width), Cm(height)
    margins = layout.margins_cm
    if margins is not None:
        for side in ("left", "right", "top", "bottom"):
            value = getattr(margins, side) if isinstance(margins, Margins) else margins
            if value is not None:
                setattr(section, side + "_margin", Cm(value))
    if text_width(section, columns) < 1 or height - section.top_margin.cm - section.bottom_margin.cm < 1:
        raise ValueError("Page margins leave less than 1 cm of text space. Reduce margins or change paper size.")
    if any(getattr(layout, k, None) for k in ('header', 'footer', 'page_numbers')):
        section.header_distance = min(section.header_distance, section.top_margin // 2)
        section.footer_distance = min(section.footer_distance, section.bottom_margin // 2)


def format_font(font, name=None, size=None, color=None):
    if name:
        font.name = name
        fonts = font._element.get_or_add_rPr().rFonts
        for key in ("w:asciiTheme", "w:hAnsiTheme"):
            fonts.attrib.pop(qn(key), None)
    if size:
        font.size = Pt(size)
    if color:
        font.color.rgb = rgb(color)


def configure_styles(doc, layout):
    normal = doc.styles["Normal"]
    format_font(normal.font, layout.font_name, layout.font_size_pt, layout.text_color)
    if layout.preset == "report":
        normal.paragraph_format.widow_control = True
        caption = doc.styles["Caption"]
        format_font(caption.font, layout.font_name, 9.5)
        caption.font.bold = False
        caption.font.italic = False
        caption.paragraph_format.space_before = Pt(4)
        caption.paragraph_format.space_after = Pt(9)
    if layout.line_spacing:
        normal.paragraph_format.line_spacing = layout.line_spacing
    if layout.paragraph_spacing_pt is not None:
        normal.paragraph_format.space_after = Pt(layout.paragraph_spacing_pt)
    for level in range(1, 7):
        style = doc.styles[f"Heading {level}"]
        if layout.preset == "report":
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.keep_together = True
            style.paragraph_format.space_before = Pt(15 if level == 1 else 12)
            style.paragraph_format.space_after = Pt(7 if level == 1 else 5)
            style.paragraph_format.line_spacing = 1.05
            style.font.bold = True
        sizes = layout.heading_sizes_pt or []
        size = sizes[level - 1] if level <= len(sizes) else None
        format_font(style.font, layout.heading_font or layout.font_name, size, layout.accent_color)
        if layout.heading_alignment:
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH[layout.heading_alignment.upper()]
    if layout.accent_color:
        format_font(doc.styles["Caption"].font, color=layout.accent_color)


def paragraph_style(doc, role, layout, font):
    """Create reusable Word styles only for roles requested by the author."""
    name = "GenFiles " + role.title()
    if name in doc.styles:
        return doc.styles[name]
    style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Normal"]
    size = layout.font_size_pt or 11.5
    scale = {"lead": 1.22, "quote": 1.12, "note": 1.0}[role]
    format_font(style.font, font, min(144, scale * size), layout.text_color)
    fmt = style.paragraph_format
    fmt.space_after = Pt(11)
    fmt.line_spacing = 1.18
    fmt.widow_control = True
    if role == "quote":
        style.font.italic = True
        fmt.left_indent = Cm(0.7)
        fmt.right_indent = Cm(0.7)
    if role == "note":
        fmt.left_indent = Cm(0.35)
        fmt.space_before = Pt(7)
        borders = OxmlElement("w:pBdr")
        edge = OxmlElement("w:left", attrs={qn("w:val"): "single", qn("w:sz"): "18",
                                            qn("w:space"): "7", qn("w:color"): str(rgb(layout.accent_color or "14645F"))})
        borders.append(edge)
        style.element.get_or_add_pPr().insert_element_before(borders, "w:spacing", "w:ind")
    return style


def apply_format(paragraph, options):
    if not options:
        return
    if options.get("alignment"):
        paragraph.alignment = WD_ALIGN_PARAGRAPH[options["alignment"].upper()]
    for key in ("space_before", "space_after"):
        if (value := options.get(key + "_pt")) is not None:
            setattr(paragraph.paragraph_format, key, Pt(value))
    for key in ("page_break_before", "keep_with_next", "line_spacing"):
        if options.get(key) is not None:
            setattr(paragraph.paragraph_format, key, options[key])
    for element in paragraph.iter_inner_content():
        runs = element.runs if hasattr(element, "runs") else [element]
        for run in runs:
            format_font(run.font, options.get("font_name"), options.get("font_size_pt"), options.get("color"))
            for key in ("bold", "italic", "underline"):
                if options.get(key) is not None:
                    setattr(run, key, options[key])


def _field_mark(paragraph, kind):
    mark = OxmlElement("w:fldChar")
    mark.set(qn("w:fldCharType"), kind)
    paragraph.add_run()._r.append(mark)


def _field_start(paragraph, instruction):
    _field_mark(paragraph, "begin")
    code = OxmlElement("w:instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instruction} "
    paragraph.add_run()._r.append(code)
    _field_mark(paragraph, "separate")


def _field(paragraph, instruction):
    _field_start(paragraph, instruction)
    _field_mark(paragraph, "end")


def configure_bands(section, layout, separate_cover):
    for name in ("header", "footer"):
        text = getattr(layout, name)
        auto_page = (name == "footer" and layout.page_numbers
                     and "{page}" not in (layout.header or "") + (layout.footer or ""))
        if not text and not auto_page:
            continue
        band = getattr(section, name)
        p = band.paragraphs[0] if band.paragraphs else band.add_paragraph()
        if text:
            p.style = "Normal"
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH[getattr(layout, name + "_alignment").upper()]
            for segment in re.split(r"(\{pages?\})", text):
                if segment in ("{page}", "{pages}"):
                    _field(p, "PAGE" if segment == "{page}" else "NUMPAGES")
                elif segment:
                    p.add_run(segment)
        if auto_page:
            if p.text or p._p.xpath("./w:r"):
                p.paragraph_format.tab_stops.add_tab_stop(Cm(text_width(section) - 0.05), WD_TAB_ALIGNMENT.RIGHT)
                p.add_run("\t")
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _field(p, "PAGE")
        if text or not layout.uses_template:
            for run in p.runs:
                format_font(run.font, layout.font_name, 9, layout.accent_color or layout.text_color)
        if text and section.different_first_page_header_footer:
            _copy_band(band, getattr(section, "first_page_" + name))
        if text and section._document_part.document.settings.odd_and_even_pages_header_footer:
            _copy_band(band, getattr(section, "even_page_" + name))
    if layout.page_number_start or separate_cover:
        start = OxmlElement("w:pgNumType")
        start.set(qn("w:start"), str(layout.page_number_start or 1))
        section._sectPr.insert_element_before(start, "w:cols", "w:docGrid")


def add_contents(doc, items, layout):
    """Cache heading labels in a native TOC and point page references at bookmarks."""
    headings = [(i, item) for i, item in enumerate(items)
                if item.get("type") == "ParagraphHeader" and item["level"] <= layout.toc_depth]
    if not headings:
        raise ValueError("A table of contents needs at least one heading within toc_depth.")
    title = doc.add_paragraph()
    title.paragraph_format.keep_with_next = True
    run = title.add_run(layout.toc_title)
    run.bold = True
    format_font(run.font, layout.heading_font or layout.font_name, 20, layout.accent_color)
    for position, (i, item) in enumerate(headings):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm((item["level"] - 1) * 0.45)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(text_width(doc.sections[-1]) - 0.05),
                                                  WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        if position == 0:
            _field_start(p, f'TOC \\o "1-{layout.toc_depth}" \\h \\z \\u')
        p.add_run(item["text"]).bold = item["level"] == 1
        p.add_run("\t")
        _field(p, f"PAGEREF _GenFiles{i} \\h")
        if position == len(headings) - 1:
            _field_mark(p, "end")
    update = OxmlElement("w:updateFields")
    update.set(qn("w:val"), "true")
    doc.settings.element.append(update)


def bookmark_heading(paragraph, index):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(index))
    start.set(qn("w:name"), f"_GenFiles{index}")
    paragraph._p.insert_element_before(start, "w:r")
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(index))
    paragraph._p.append(end)
