from io import BytesIO
import json
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image
from pydantic import ValidationError

from tools.docx_tool import edit_docx, full_context_docx
from utils.pydantic_models_arguments import WordEdit
from utils.pydantic_models_endpoints import EditDocxRequest
from utils.word_edit import edit_document


PRICE = {"table": 0, "row": 1, "column": 1}


def sample():
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Shop"
    doc.sections[0].footer.paragraphs[0].text = "Footer"
    doc.add_heading("Preise", 1)
    paragraph = doc.add_paragraph()
    paragraph.add_run("Grüner ").bold = True
    paragraph.add_run("Tee").italic = True
    paragraph.add_run(" und Tee.")
    image = BytesIO()
    Image.new("RGB", (20, 10), "green").save(image, "PNG")
    paragraph.add_run().add_picture(image)
    table = doc.add_table(rows=2, cols=2, style="Light List Accent 1")
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Angebote"
    table.cell(1, 0).text = "Tee"
    price = table.cell(1, 1).paragraphs[0]
    price.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    price.add_run("4,90").bold = True
    price.add_run(" €")
    doc.add_comment(runs=price.runs[0], text="Prüfen", author="Review")
    doc.add_paragraph("Ende")
    stream = BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream


def apply(*changes):
    return Document(edit_document(sample(), [WordEdit(**change) for change in changes]))


class WordEditTests(unittest.TestCase):
    def test_restyle_paragraph_and_cell_preserves_contents(self):
        doc = apply({"action": "format", "index": 1, "format": {"font_size_pt": 14, "color": "116699"}},
                    {"action": "format", "cell": PRICE, "fill": "#FFCCAA", "format": {"bold": False}})
        p = doc.paragraphs[1]
        self.assertEqual(p.text, "Grüner Tee und Tee.")
        self.assertEqual(p.runs[0].font.size.pt, 14)
        self.assertEqual(str(p.runs[0].font.color.rgb), "116699")
        self.assertTrue(p.runs[0].bold)
        self.assertEqual(len(doc.inline_shapes), 1)
        cell = doc.tables[0].cell(1, 1)
        self.assertEqual(cell.text, "4,90 €")
        self.assertFalse(cell.paragraphs[0].runs[0].bold)
        self.assertEqual(cell._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["FFCCAA"])

    def test_price_edit_preserves_package_and_style(self):
        source = sample()
        original = source.getvalue()
        result = edit_document(source, [WordEdit(cell=PRICE, find="4,90", text="12,50")])
        self.assertEqual(source.getvalue(), original)
        with ZipFile(source) as before, ZipFile(result) as after:
            self.assertEqual(before.namelist(), after.namelist())
            self.assertEqual([name for name in before.namelist() if before.read(name) != after.read(name)],
                             ["word/document.xml"])
        doc = Document(result)
        self.assertEqual(len(doc.inline_shapes), 1)
        self.assertEqual([comment.text for comment in doc.comments], ["Prüfen"])
        self.assertEqual(doc.tables[0].style.name, "Light List Accent 1")
        self.assertEqual(doc.tables[0].cell(1, 0).text, "Tee")
        price = doc.tables[0].cell(1, 1).paragraphs[0]
        self.assertEqual(price.text, "12,50 €")
        self.assertTrue(price.runs[0].bold)
        self.assertEqual(price.alignment, WD_ALIGN_PARAGRAPH.RIGHT)

    def test_cross_run_match_keeps_drawing_and_surrounding_text(self):
        doc = apply({"index": 1, "find": "Grüner Tee", "text": "Schwarzer Kaffee"})
        self.assertEqual(doc.paragraphs[1].text, "Schwarzer Kaffee und Tee.")
        self.assertEqual(len(doc.inline_shapes), 1)
        self.assertTrue(doc.paragraphs[1].runs[0].bold)
        self.assertTrue(doc.paragraphs[1].runs[1].italic)

    def test_multiple_insertions_keep_original_indices(self):
        doc = apply({"action": "insert_before", "index": 1, "text": "A"},
                    {"action": "insert_after", "index": 1, "text": "B"},
                    {"action": "insert_after", "index": 1, "text": "C"},
                    {"index": 2, "text": "Schluss"},
                    {"action": "append", "text": "D"})
        self.assertEqual([p.text for p in doc.paragraphs],
                         ["Preise", "A", "Grüner Tee und Tee.", "B", "C", "Schluss", "D"])

    def test_cell_insert_and_followup_change(self):
        doc = apply({"cell": PRICE, "action": "insert_after", "text": "inkl. MwSt."},
                    {"cell": PRICE, "text": "5,90 €"})
        self.assertEqual(doc.tables[0].cell(1, 1).text, "5,90 €\ninkl. MwSt.")

    def test_invalid_or_ambiguous_batch_never_publishes(self):
        for invalid in [{"index": 999}, {"index": 1, "find": "Tee"},
                        {"cell": PRICE, "find": "9,99"}, {"cell": dict(PRICE, row=9)}]:
            with self.subTest(invalid=invalid), patch("tools.docx_tool.download_file", return_value=sample()), \
                    patch("tools.docx_tool.publish_office") as publish:
                body = EditDocxRequest(file_id="id", file_name="test.docx", edits=[
                    {"index": 0, "text": "Changed"}, {**invalid, "text": "Test"}])
                response = edit_docx(body, {}, "", False, "")
                self.assertIn("edits[1]", response["error"]["message"])
                publish.assert_not_called()

    def test_inspection_exposes_read_only_parts(self):
        with patch("tools.docx_tool.download_file", return_value=sample()):
            result = json.loads(full_context_docx("id", "sample.docx", {}, ""))
        parts = {part["type"]: part for part in result["read_only"]}
        self.assertEqual(parts["header"]["text"], "Shop")
        self.assertEqual(parts["footer"]["text"], "Footer")
        self.assertEqual(parts["comment"]["text"], "Prüfen")
        self.assertEqual(parts["image"]["content_type"], "image/png")
        self.assertEqual(result["body"][1]["drawings"], 1)
        self.assertEqual(len(result["body"][2]["rows"][0]), 1)

    def test_input_validation(self):
        for invalid in [{}, {"index": 1, "cell": PRICE}, {"action": "append", "index": 0},
                        {"index": 1, "action": "insert_after", "find": "x"}]:
            with self.subTest(invalid=invalid), self.assertRaises(ValidationError):
                WordEdit(text="New", **invalid)
