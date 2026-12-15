import unittest
from io import BytesIO

from docx import Document
from pydantic import ValidationError

from utils.document_builder import build_docx_from_dict
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.pydantic_models_endpoints import DocxBodyElements


def request(elements):
    return DocxBodyElements(
        document_cover=dict(title="Kaffee", subtitle="", description="", author="",
                            month="", year="", page_break=False),
        columns_body=1, file_name="Kaffee", document_elements=elements, output_format="both",
    )


class GroupedElementsTests(unittest.TestCase):
    def test_brochure_with_eight_grouped_sections_and_table(self):
        elements = [{"header": {"level": 1 if i in (0, 6, 7) else 2, "text": f"Titel {i}"},
                     "paragraph": {"text": f"Absatz {i}"}} for i in range(8)]
        elements.insert(7, {"table": {"table_headers": ["Produkt"], "table_rows": [["Kaffee"]]}})
        sections = generate_word_template_body_check(request(elements))
        self.assertEqual(len(sections), 17)
        self.assertEqual(sections[14]["type"], "Table")
        doc = Document(build_docx_from_dict({"sections": sections}, BytesIO(), {}, ""))
        self.assertEqual([p.text for p in doc.paragraphs],
                         [s for i in range(8) for s in (f"Titel {i}", f"Absatz {i}")])
        self.assertEqual(doc.tables[0].cell(1, 0).text, "Kaffee")

    def test_heading_first_and_null_fields_ignored(self):
        item = {"type": "ParagraphHeader", "paragraph": {"text": "Text"}, "table": None,
                "header": {"level": 1, "text": "Titel"}}
        body = request([item])
        self.assertEqual([e.type for e in body.document_elements], ["ParagraphHeader", "ParagraphBody"])

    def test_invalid_grouped_content_still_rejected(self):
        group = {"header": {"level": 1, "text": "Titel"}, "paragraph": {"text": "Text"}}
        for invalid in [{"type": "Image"}, {"paragraph": {}}, {"header": {"level": 9, "text": "x"}}]:
            with self.subTest(invalid=invalid), self.assertRaises(ValidationError):
                request([{**group, **invalid}])
