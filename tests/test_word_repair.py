from io import BytesIO
import json
import os
import shutil
import subprocess
import unittest
from unittest.mock import patch

from docx import Document
from docx.shared import Cm, Pt
from PIL import Image

from tools.docx_tool import generate_word_from_template
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.pydantic_models_endpoints import DocxBodyElements
from utils.word_repair import _trial, repair_plan, verified_copy


def source_file():
    doc = Document()
    doc.add_paragraph("Introduction")
    doc.add_paragraph("Explicit").paragraph_format.space_after = Cm(1)
    image = BytesIO()
    Image.new("RGB", (90, 100)).save(image, "PNG")
    doc.add_picture(image, width=Cm(9))
    output = BytesIO()
    doc.save(output)
    return output


def plan(source, **options):
    return repair_plan(source, {"layout": {"preset": "report"}, "sections": [], **options})


class WordRepairTests(unittest.TestCase):
    def test_explicit_breaks_and_designs_excluded(self):
        src = source_file()
        for options in ({"columns_body": 2}, {"include_cover": True},
                        {"layout": {"preset": "report", "template_name": "Company.docx"}},
                        {"layout": {"preset": "classic"}},
                        {"sections": [{"format": {"page_break_before": True}}]},
                        {"sections": [{"type": "SectionBreak"}]}):
            with self.subTest(options=options):
                self.assertIsNone(plan(src, **options))

    def test_preserve_manual_spacing_and_dimensions(self):
        src = source_file()
        trial, changes = _trial(src, plan(src, sections=[{"type": "Image", "width_cm": 9}]))
        self.assertEqual(changes, ["paragraph_spacing"])
        doc = Document(trial)
        self.assertAlmostEqual(doc.paragraphs[1].paragraph_format.space_after.cm, 1, places=2)
        self.assertEqual(doc.inline_shapes[0].width, Cm(9))
        auto, changes = _trial(src, plan(src))
        self.assertIn("image_size", changes)
        self.assertEqual(Document(auto).inline_shapes[0].height, Cm(9))

    def test_adaptive_table_spacing_preserves_manual_dimensions(self):
        doc = Document()
        table = doc.add_table(rows=2, cols=1)
        for row in table.rows:
            fmt = row.cells[0].paragraphs[0].paragraph_format
            fmt.space_before = fmt.space_after = Pt(4)
        src = BytesIO()
        doc.save(src)
        settings = plan(src, sections=[{"type": "Table", "merge_cells": [], "cell_formats": []}])
        for fill, points in [(10, 3), (22, 2)]:
            trial, changes = _trial(src, settings, [98, fill])
            self.assertEqual(changes, ["table_spacing"])
            table = Document(trial).tables[0]
            self.assertEqual(table.cell(0, 0).paragraphs[0].paragraph_format.space_before, Pt(4))
            self.assertEqual(table.cell(1, 0).paragraphs[0].paragraph_format.space_before, Pt(points))
        settings = plan(src, sections=[{"type": "Table", "cell_padding_cm": 0}])
        self.assertEqual(_trial(src, settings, [98, 22]), (None, []))

    def test_discard_unsafe_or_ineffective_trial(self):
        src = source_file()
        for updates in ({"warnings": [{"code": "text_near_page_edge"}]},
                        {"text": {"missing_tokens": 1}}, {"page_count": 2, "body_fill_percent": [98, 10]}):
            before = {"body_fill_percent": [99, 12], "text": {"missing_tokens": 0},
                      "unverified": [], "page_count": 2, "warnings": []}
            after = {**before, "page_count": 1, **updates}
            original = (BytesIO(), before, BytesIO())
            with self.subTest(updates=updates), patch("utils.office_export.convert_to_pdf"), \
                    patch("utils.pdf_inspection.inspect_pdf", return_value=(after, BytesIO())):
                result, checked = verified_copy(src, original, None, plan(src))
                self.assertIs(result, src)
                self.assertIs(checked, original)
                self.assertEqual(before["layout_adjustment"]["reason"], "no_verified_improvement")

    @unittest.skipUnless(os.getenv("GENFILES_OFFLINE_PDF") == "1", "Docker fonts and PDF worker")
    def test_verified_copy_publishes_matching_files(self):
        body = DocxBodyElements(file_name="Test", document_elements=[
            {"header": {"level": 1, "text": "Kaffee im Direktvertrieb"}},
            *[{"paragraph": {"text": f"Position {n}    Kaffee aus dem Hochland"}} for n in range(1, 32)]])
        files = {}

        def upload(**kwargs):
            files[kwargs["file_type"]] = BytesIO(kwargs["file_data"].getvalue())
            return {"url": "test"}, {}

        with patch("utils.office_export.upload_file", side_effect=upload), \
                patch("utils.office_export.get_user_id", return_value="user"):
            result = generate_word_from_template(body.document_cover, None, generate_word_template_body_check(body),
                "Test", {"headers": "Bearer test"}, "owui", False, "", "both", layout=body.layout,
                quality_check=True)
        quality = json.loads(result)["quality"]
        self.assertEqual(set(files), {"docx", "pdf", "png"})
        self.assertTrue(quality["layout_adjustment"]["applied"], quality)
        self.assertEqual(quality["layout_adjustment"]["before_pages"], 2)
        self.assertEqual(quality["page_count"], 1)
        self.assertEqual(len(Document(files["docx"]).paragraphs), 32)
        checked, _ = inspect_pdf(files["pdf"], files["docx"], "docx")
        self.assertEqual(checked["text"]["missing_tokens"], 0)
        self.assertEqual(checked["page_count"], 1)


@unittest.skipUnless(shutil.which("pdftotext") and os.getenv("GENFILES_OFFLINE_PDF") == "1", "Docker fonts")
class UnicodeExportTests(unittest.TestCase):
    def test_multilingual_text_and_embedded_fonts(self):
        doc = Document()
        doc.styles["Normal"].font.name = "Carlito"
        lines = ["Grüße aus Köln – ÄÖÜ äöü ß ẞ € „Café“", "Český Łódź Ελληνικά Київ",
                 "東京 京都 中文 한국어", "العربية עברית हिन्दी ไทย", "✓ ★ → ∞ ≈ ≥ ☕ 😀"]
        for line in lines:
            doc.add_paragraph(line)
        src = BytesIO()
        doc.save(src)
        pdf = convert_to_pdf(src, "docx")
        text = subprocess.check_output(["pdftotext", "-enc", "UTF-8", "-", "-"], input=pdf.getvalue()).decode()
        for word in " ".join(lines).split():
            self.assertIn(word, text)
        info = subprocess.check_output(["pdfinfo", "-"], input=pdf.getvalue()).decode()
        self.assertRegex(info, r"Tagged:\s+yes")
        quality, _ = inspect_pdf(pdf, src, "docx")
        self.assertFalse(quality["warnings"], quality)
        fonts = " ".join(quality["pdf_fonts"])
        for family in ("CJK", "Devanagari", "Thai", "Arabic"):
            self.assertIn(family, fonts)
