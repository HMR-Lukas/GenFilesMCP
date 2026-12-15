from io import BytesIO

from pptx import Presentation
from pptx.util import Inches

from utils.office_export import publish_office


def generate_powerpoint(slides, file_name, request, url, enable_knowledge, knowledge_name, output_format="original", quality_check=False):
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    for spec in slides:
        slide = deck.slides.add_slide(deck.slide_layouts[1 if spec.bullets else 0])
        for shape in slide.placeholders:
            shape.width = deck.slide_width - 2 * shape.left
        slide.shapes.title.text = spec.title
        if spec.bullets:
            slide.placeholders[1].text = "\n".join(spec.bullets)
    buffer = BytesIO()
    deck.save(buffer)
    buffer.seek(0)
    return publish_office(buffer, "pptx", file_name, request, url, enable_knowledge, knowledge_name, output_format, quality_check)
