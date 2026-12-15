from utils.word_table import add_word_table
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import math2docx
import os
import numpy as np
from utils.download_file import download_file
from utils.web_image import download_web_image
from utils.authorization import _get_bearer_token
from utils.img_dimensions import img_dimensions
import re
from utils.logger import get_logger

logger = get_logger(__name__)

def vertical_center(metadata_dict: dict, doc: Document) -> int:
    """
    Estimate how many empty lines are needed to vertically center cover metadata.

    The function approximates text height using predefined font-size heuristics
    and page margins from the first document section.

    Args:
        metadata_dict (dict): Cover metadata containing keys such as title,
            subtitle, description, author, month, and year.
        doc (Document): Target python-docx document used to read page metrics.

    Returns:
        int: Number of empty lines to insert before cover content.
    """
    # Constantes
    EMU_INCH = 914400
    CHAR_WIDTH_FACTOR = 0.7  # Ancho promedio de cada carácter como fracción del tamaño de la fuente
    DEFAULT_LINE_HEIGHT = 0.1667  # Altura de línea en pulgadas (12 pt)

    # Tamaños de fuente por clave (en pulgadas)
    font_sizes = {
        'title': 0.5,
        'subtitle': DEFAULT_LINE_HEIGHT,
        'description': DEFAULT_LINE_HEIGHT,
        'author': DEFAULT_LINE_HEIGHT,
        'month': DEFAULT_LINE_HEIGHT,
        'year': DEFAULT_LINE_HEIGHT,
    }

    # Dimensiones de página y márgenes (en pulgadas)
    section = doc.sections[0]
    page_height = section.page_height / EMU_INCH
    page_width = section.page_width / EMU_INCH
    top_margin = section.top_margin / EMU_INCH
    bottom_margin = section.bottom_margin / EMU_INCH
    left_margin = section.left_margin / EMU_INCH
    right_margin = section.right_margin / EMU_INCH

    # Ancho útil de página
    useful_width = page_width - left_margin - right_margin

    # Calcular espacio vertical total usado
    total_vertical_space_used = 0.0
    keys = ['title', 'subtitle', 'description', 'author', 'month', 'year']

    for key in keys:
        text = metadata_dict.get(key, "")
        length = len(text)
        font_size = font_sizes.get(key, DEFAULT_LINE_HEIGHT)
        text_width = length * font_size * CHAR_WIDTH_FACTOR
        lines_used = int(np.ceil(text_width / useful_width)) if useful_width > 0 else 1
        # Espacio vertical: líneas * altura de línea + interlineado extra
        space_used = lines_used * font_size + max(0, lines_used - 1) * font_size
        total_vertical_space_used += space_used

    # Espacio restante y líneas vacías
    useful_height = page_height - top_margin - bottom_margin
    remaining_space = (useful_height - total_vertical_space_used) / 2
    empty_lines = np.ceil(remaining_space / (2 * DEFAULT_LINE_HEIGHT))  # Manteniendo la lógica original

    logger.info(f"=> Vertical centering calculated.")

    return int(empty_lines)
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

def build_docx_from_dict(doc_dict, buffer, request, URL):
    """
    Build a DOCX document from a normalized dictionary representation.

    The function generates a cover, optional page break/columns, and body
    elements (headers, paragraphs, lists, tables, images, and equations).
    Images are downloaded using the request authorization header; when an image
    cannot be loaded, a placeholder caption is inserted.

    Args:
        doc_dict (dict): Structured document definition with metadata and
            sections.
        buffer (BytesIO): Writable in-memory buffer where the DOCX is saved.
        request: Incoming request object used to extract authorization.
        URL (str): Base URL for file-download operations.

    Returns:
        BytesIO: The input buffer positioned at the beginning with DOCX content.

    Raises:
        ValueError: If a table element is missing required headers or rows.
    """
    logger.info("=> Starting document generation ...")

    metadata_data = doc_dict.get("metadata", {})
    sections_data = doc_dict.get("sections", [])
    # Sort sections by index_element
    sections_data.sort(key=lambda x: x.get("index_element", 0))
    font = doc_dict.get("font", "Times New Roman")
    columns_body = doc_dict.get("columns_body", 1)
    columns_body = int(columns_body)
    if columns_body > 2:
        columns_body = 2  # Limitar a máximo 2 columnas
    elif columns_body < 1:
        columns_body = 1  # Mínimo 1 columna

    doc = Document()

    meta = {key: value.replace("*", "").strip() for key, value in metadata_data.items()
            if key in ("title", "subtitle", "description", "author", "month", "year")
            and isinstance(value, str) and value.replace("*", "").strip()}
    page_break_requested = bool(meta) and str(metadata_data.get("page_break", False)).lower() == "true"
    if page_break_requested:
        for _ in range(vertical_center(meta, doc)):
            doc.add_paragraph("")

    date = " ".join(meta[key] for key in ("month", "year") if key in meta)
    for key in ("title", "subtitle", "description", "author", "date"):
        text = date if key == "date" else meta.get(key)
        if not text:
            continue
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(f"Autor: {text}" if key == "author" else text)
        run.font.name = font
        run.font.size = Inches(0.5 if key == "title" else 12 / 72)
        run.bold = key == "title"
        run.italic = key == "subtitle"

    if columns_body > 1:
        # Si hay columnas, usamos el section break para controlar el salto de página
        section_type = WD_SECTION_START.NEW_PAGE if page_break_requested else WD_SECTION_START.CONTINUOUS
        new_section = doc.add_section(start_type=section_type) if meta else doc.sections[0]
        sectPr = new_section._sectPr
        cols = sectPr.find(qn('w:cols'))
        if cols is None:
            cols = OxmlElement('w:cols')
            sectPr.append(cols)
        cols.set(qn('w:num'), str(columns_body))
    elif page_break_requested:
        # Si no hay columnas pero sí salto, usamos salto manual
        doc.add_page_break()
    
    # Contadores para numeración automática de captions
    equation_counter = 1
    
    for item in sections_data:
        # Detect type using the discriminator first if available
        item_type = item.get("type", None)
        
        if item_type == "ParagraphHeader" or ("text" in item and "level" in item):  # ParagraphHeader
            heading = doc.add_heading(item["text"], level=item.get("level", 2))
            # if item.get("alignment") == "center":
            #     heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if heading.runs:
                heading.runs[0].font.name = font
        
        elif item_type == "ParagraphBody" or (item_type is None and "text" in item and "bold" not in item):  # ParagraphBody
            current_paragraph = doc.add_paragraph()
            current_paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            # Parse text for **bold** and *italic*
            segments = parse_markdown_text(item.get("text", ""))
            for seg in segments:
                run = current_paragraph.add_run(seg['text'])  # Agregar salto de línea después de cada segmento para mantener formato
                run.bold = seg['bold']
                run.italic = seg['italic']
                run.font.size = Inches(12 / 72)
                run.font.name = font

        elif item_type == "ParagraphListItem" or "items" in item:  # ParagraphListItem
            for it in item["items"]:
                p = doc.add_paragraph(style='List Bullet' if item.get("list_style") == "List Bullet" else 'List Number')
                segments = parse_markdown_text(it)
                for seg in segments:
                    run = p.add_run(seg['text'])
                    run.bold = seg['bold']
                    run.italic = seg['italic']
                    run.font.size = Inches(12 / 72)
                    run.font.name = font
        
        elif item_type == "Table" or "table_headers" in item:  # Table
            add_word_table(doc, item, font, columns_body)

        elif item_type == "Image" or "id" in item or "url" in item:
            web_url = item.get("url")
            try:
                if web_url:
                    image_file = download_web_image(web_url)
                else:
                    image_file = download_file(URL, _get_bearer_token(request), item["id"])
                if isinstance(image_file, dict) and "error" in image_file:
                    raise ValueError(image_file["error"]["message"])
                if not image_file or (hasattr(image_file, 'getbuffer') and len(image_file.getbuffer()) == 0):
                    raise ValueError("Downloaded image is empty or invalid.")
                img_width, img_height = img_dimensions(image_file, body_columns=columns_body)
                doc.add_picture(image_file, width=Inches(img_width), height=Inches(img_height))
                last_paragraph = doc.paragraphs[-1] 
                last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception as e:
                if web_url:
                    raise
                logger.warning(f"Failed to load image {item['id']}: {e}. Adding placeholder.")
                doc.add_paragraph(f"[Image Placeholder: {item.get('caption', 'No caption')}]", style='Caption')
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if item.get("caption"):
                p = doc.add_paragraph(item["caption"], style='Caption')
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        elif item_type == "Equation" or "latex" in item:  # Equation
            p = doc.add_paragraph()
            math2docx.add_math(p, item["latex"])
            if item.get("caption"):
                caption_text = item.get("caption", f"Equation {equation_counter}: ")
                if not item.get("caption"):
                    equation_counter += 1
                p_cap = doc.add_paragraph(caption_text, style='Caption')
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        

    logger.info("=> Document generation completed!")
    doc.save(buffer)
    buffer.seek(0)
    return buffer
