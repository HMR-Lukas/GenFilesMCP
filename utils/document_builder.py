from copy import deepcopy
from utils.word_sections import start_section, add_watermark
from utils.word_table import add_word_table
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import math2docx
from utils.design_library import load_design
from utils.word_layout import (add_contents, apply_format, bookmark_heading, configure_bands,
                               configure_page, configure_styles, format_font, import_bands,
                               import_design, text_width)
from utils.file_limits import MAX_DOWNLOAD, check_image, check_office
from utils.download_file import download_file
from utils.web_image import download_web_image
from utils.authorization import _get_bearer_token
from utils.img_dimensions import img_dimensions
import re

def parse_markdown_text(text):
    """
    Parse a text string with simple Markdown emphasis into styled segments.

    Supports only `**bold**` and `*italic*` inline patterns.

    Args:
        text (str): Raw text that may contain Markdown emphasis.

    Returns:
        list[dict]: A sequence of segments with `text`, `bold`, and `italic`
        flags, preserving input order.
    """
    # Parse **bold** and *italic* in text
    # Split on ** and * patterns
    pattern = r'(\*\*.*?\*\*|\*.*?\*)'
    parts = re.split(pattern, text)
    segments = []
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            segments.append({'text': part[2:-2], 'bold': True, 'italic': False})
        elif part.startswith('*') and part.endswith('*'):
            segments.append({'text': part[1:-1], 'bold': False, 'italic': True})
        else:
            segments.append({'text': part, 'bold': False, 'italic': False})
    return segments

def _image(doc, item, request, url, columns, logo=False):
    image = (download_web_image(item["url"]) if item.get("url") else
             download_file(url, _get_bearer_token(request), item["id"]))
    if isinstance(image, dict):
        raise ValueError(image["error"]["message"])
    check_image(image)
    embedded = sum(len(part.blob) for part in doc.part.package.image_parts)
    if embedded + len(image.getbuffer()) > MAX_DOWNLOAD:
        raise ValueError("Embedded images exceed 32 MiB for this document.")
    w, h = img_dimensions(image, body_columns=columns)
    section = doc.sections[-1]
    max_height = section.page_height.cm - section.top_margin.cm - section.bottom_margin.cm
    width = min(item.get("width_cm") or (4 if logo else w * 2.54), text_width(section, columns),
                max_height * (0.25 if logo else 0.9) * w / h)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH[item.get("alignment", "center").upper()]
    p.add_run().add_picture(image, width=Cm(width), height=Cm(width * h / w))
    p.paragraph_format.keep_with_next = bool(item.get("caption"))


def _cover(doc, meta, layout, font, request, url):
    if meta.get("logo"):
        _image(doc, meta["logo"], request, url, 1, logo=True)
    date = " ".join(meta.get(k, "").strip() for k in ("month", "year")).strip()
    for key in ("title", "subtitle", "description", "author", "date"):
        text = date if key == "date" else meta.get(key, "").replace("*", "").strip()
        if not text:
            continue
        label = meta.get("author_label", "Autor")
        if layout.uses_template and key in ("title", "subtitle"):
            p = doc.add_paragraph(text, style=key.title())
            format_font(p.runs[0].font, layout.heading_font or font, color=layout.accent_color)
            if key == "title":
                apply_format(p, meta.get("title_format"))
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"{label}: {text}" if key == "author" and label else text)
        run.bold = key == "title"
        run.italic = key == "subtitle"
        if key == "title":
            format_font(run.font, layout.heading_font or font, 36, layout.accent_color)
            apply_format(p, meta.get("title_format"))
        else:
            format_font(run.font, font, 16 if key == "subtitle" else 12, layout.text_color)


def _paragraph(doc, item, text, layout, font, style=None):
    p = doc.add_paragraph(style=style)
    if not style:
        alignment = layout.alignment or ("justify" if not layout.uses_template else None)
        if alignment:
            p.alignment = WD_ALIGN_PARAGRAPH[alignment.upper()]
    for segment in parse_markdown_text(text):
        if not segment["text"]:
            continue
        run = p.add_run(segment["text"])
        if segment["bold"]:
            run.bold = True
        if segment["italic"]:
            run.italic = True
        size = layout.font_size_pt or (None if layout.uses_template else 12)
        format_font(run.font, font, size, layout.text_color)
    apply_format(p, item.get("format"))


def build_docx_from_dict(doc_dict, buffer, request, URL):
    """Render a structured document using optional layout and reference styles."""
    doc = Document()
    layout, source = load_design(doc_dict.get("layout"), request, URL)
    items = sorted(doc_dict.get("sections", []), key=lambda x: x.get("index_element", 0))
    columns = doc_dict.get("columns_body")
    reference_style = None
    reference_cols = None
    reference = None
    if layout.template_file_id:
        source = download_file(URL, _get_bearer_token(request), layout.template_file_id)
        if isinstance(source, dict):
            raise ValueError(source["error"]["message"])
    if source is not None:
        check_office(source, 'docx')
        reference = import_design(doc, source)
        reference_cols = reference.sections[-1]._sectPr.find(qn("w:cols"))
        if columns is None and reference_cols is not None:
            columns = int(reference_cols.get(qn("w:num"), "1"))
            if columns not in (1, 2):
                raise ValueError("This reference has more than two columns. Specify columns_body=1 or 2.")
        if reference.tables and reference.tables[0].style is not None:
            reference_style = reference.tables[0].style.name
    columns = columns or 1
    configure_page(doc.sections[0], layout, columns)
    configure_styles(doc, layout)
    font = layout.font_name or (None if reference else doc_dict.get("font", "Times New Roman"))

    include = doc_dict.get("include_cover")
    meta = dict(doc_dict.get("metadata") or {}) if include is not False else {}
    has_meta = bool(meta.get("logo")) or any(meta.get(k, "").replace("*", "").strip()
        for k in ("title", "subtitle", "description", "author", "month", "year"))
    if include and not has_meta:
        meta["title"] = doc_dict.get("file_name", "Document")
        has_meta = True
    separate = include is True or (has_meta and meta.get("page_break", False))
    if has_meta:
        _cover(doc, meta, layout, font, request, URL)
    if separate:
        doc.add_section(WD_SECTION_START.NEW_PAGE)
        # A first-section margin is honored by both Writer and Word.
        cover = doc.sections[0]
        room = cover.page_height - cover.top_margin - cover.bottom_margin
        cover.top_margin += int(room * (0.18 if meta.get("logo") else 0.28))
    section = doc.sections[-1]
    if separate:
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
    if reference:
        import_bands(reference, section, layout)
    configure_bands(section, layout, separate)
    if layout.table_of_contents:
        add_contents(doc, items, layout)
        if layout.toc_page_break and columns == 1:
            doc.add_page_break()
    if columns == 2:
        if layout.table_of_contents or (has_meta and not separate):
            new_page = layout.table_of_contents and layout.toc_page_break
            section = doc.add_section(WD_SECTION_START.NEW_PAGE if new_page else WD_SECTION_START.CONTINUOUS)
            for restart in section._sectPr.xpath("./w:pgNumType"):
                section._sectPr.remove(restart)
        cols = section._sectPr.find(qn("w:cols"))
        if cols is None:
            cols = OxmlElement("w:cols")
            section._sectPr.append(cols)
        if reference_cols is not None and reference_cols.get(qn("w:num")) == "2":
            cols.attrib.update(reference_cols.attrib)
            for child in reference_cols:
                cols.append(deepcopy(child))
        cols.set(qn("w:num"), "2")

    for index, item in enumerate(items):
        kind = item.get("type")
        if kind == "SectionBreak":
            if index == 0 or index == len(items)-1 or items[index-1].get("type") == "SectionBreak":
                raise ValueError("Place a section break between two content elements.")
            columns = start_section(doc, item, columns)
        elif kind == "ParagraphHeader" or ("text" in item and "level" in item):
            heading = doc.add_heading(item["text"], level=item.get("level", 2))
            if not reference and not layout.heading_alignment:
                heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if heading.runs:
                format_font(heading.runs[0].font, layout.heading_font or font)
            apply_format(heading, item.get("format"))
            if layout.table_of_contents and item["level"] <= layout.toc_depth:
                bookmark_heading(heading, index)
        elif kind == "ParagraphBody" or (kind is None and "text" in item):
            _paragraph(doc, item, item["text"], layout, font)
        elif kind == "ParagraphListItem" or "items" in item:
            for text in item["items"]:
                _paragraph(doc, item, text, layout, font, item.get("list_style", "List Number"))
        elif kind == "Table" or "table_headers" in item:
            add_word_table(doc, item, font, columns, layout, reference_style)
        elif kind in ("Image", "Equation") or any(key in item for key in ("id", "url", "latex")):
            if "latex" in item:
                math2docx.add_math(doc.add_paragraph(), item["latex"])
            else:
                _image(doc, item, request, URL, columns)
            if item.get("caption"):
                caption = doc.add_paragraph(item["caption"], style="Caption")
                caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if layout.watermark:
        add_watermark(doc, layout.watermark, separate)
    doc.save(buffer)
    buffer.seek(0)
    return buffer
