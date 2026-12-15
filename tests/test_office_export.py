import json
import shutil
import subprocess
import unittest
from io import BytesIO
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from pptx import Presentation

from utils.office_export import convert_to_pdf, export_uploaded_pdf, publish_office
from utils.word_pdf import prepare_word_pdf


def office_file(extension):
    buffer = BytesIO()
    if extension == "docx":
        doc = Document()
        doc.add_heading("Preisliste", 1)
        doc.add_paragraph("Grüner Tee und Kaffee")
        table = doc.add_table(rows=2, cols=2)
        table.style = "Light Shading Accent 1"
        table.cell(0, 0).text = "Produkt"
        table.cell(0, 1).text = "Preis"
        table.cell(1, 0).text = "Grüner Tee"
        table.cell(1, 1).text = "4,90 €"
    elif extension == "xlsx":
        doc = Workbook()
        doc.active["A1"] = "Preisliste"
    else:
        doc = Presentation()
        slide = doc.slides.add_slide(doc.slide_layouts[0])
        slide.shapes.title.text = "Preisliste"
    doc.save(buffer)
    buffer.seek(0)
    return buffer


class ConversionTests(unittest.TestCase):
    def test_light_list_has_explicit_column_dividers_only_in_pdf_copy(self):
        doc = Document()
        for style in ("Light List Accent 1", "Table Grid", "Light List Accent 1"):
            doc.add_table(rows=6, cols=4, style=style)
        custom = OxmlElement("w:tblBorders")
        divider = OxmlElement("w:insideV")
        divider.set(qn("w:val"), "nil")
        custom.append(divider)
        doc.tables[2]._tbl.tblPr.append(custom)
        source = BytesIO()
        doc.save(source)
        before = source.getvalue()
        converted = Document(prepare_word_pdf(source))
        self.assertEqual(source.getvalue(), before)
        path = "./w:tblPr/w:tblBorders/w:insideV"
        self.assertFalse(Document(source).tables[0]._tbl.xpath(path))
        first, grid, explicit = converted.tables
        self.assertEqual(first._tbl.xpath(path + "/@w:val"), ["single"])
        self.assertEqual(first._tbl.xpath(path + "/@w:color"), ["4F81BD"])
        self.assertFalse(grid._tbl.xpath(path))
        self.assertEqual(explicit._tbl.xpath(path + "/@w:val"), ["nil"])

    @unittest.skipUnless(shutil.which("libreoffice") or shutil.which("soffice"), "Run in Docker with LibreOffice")
    def test_real_office_files(self):
        for extension in ("docx", "xlsx", "pptx"):
            with self.subTest(extension=extension):
                pdf = convert_to_pdf(office_file(extension), extension)
                self.assertEqual(pdf.read(5), b"%PDF-")
                self.assertGreater(len(pdf.getvalue()), 1000)

    def test_bad_input(self):
        with self.assertRaises(ValueError):
            convert_to_pdf(BytesIO(b"invalid"), "docx")
        with self.assertRaises(ValueError):
            convert_to_pdf(office_file("docx"), "xlsx")

    @patch("utils.office_export.shutil.which", return_value="libreoffice")
    @patch("utils.office_export.subprocess.run")
    def test_timeout_and_missing_output(self, run, which):
        with self.assertRaisesRegex(RuntimeError, "valid PDF"):
            convert_to_pdf(office_file("docx"), "docx")
        run.side_effect = subprocess.TimeoutExpired("libreoffice", 90)
        with self.assertRaisesRegex(RuntimeError, "timed out"):
            convert_to_pdf(office_file("docx"), "docx")


class PublishTests(unittest.TestCase):
    def setUp(self):
        self.args = ({"headers": "Bearer test"}, "http://webui", False, "collection")
        self.enterContext(patch("utils.office_export.get_user_id", return_value="user"))
        self.convert = self.enterContext(patch("utils.office_export.convert_to_pdf", return_value=BytesIO(b"pdf")))
        self.upload = self.enterContext(patch("utils.office_export.upload_file"))
        self.upload.side_effect = lambda **kw: (json.dumps({"file_path_download": kw["file_data"].name}), {"id": "id"})

    def test_default_does_not_convert(self):
        result = publish_office(BytesIO(), "docx", "demo", *self.args)
        self.assertEqual(json.loads(result)["file_path_download"], "demo.docx")
        self.convert.assert_not_called()

    def test_both_links_and_knowledge(self):
        with patch("utils.office_export.create_knowledge") as knowledge:
            result = publish_office(BytesIO(), "xlsx", "demo", *self.args[:2], True, "docs", "both")
        self.assertEqual(knowledge.call_count, 2)
        for kind in ("xlsx", "pdf"):
            self.assertEqual(json.loads(result)[kind]["file_path_download"], f"demo.{kind}")

    def test_partial_failure_keeps_original(self):
        self.upload.side_effect = [('{"file_path_download":"demo.pptx"}', {}), ('{"error":"failed"}', {})]
        result = json.loads(publish_office(BytesIO(), "pptx", "demo", *self.args, "both"))
        self.assertEqual(result["pptx"]["file_path_download"], "demo.pptx")
        self.assertEqual(result["pdf"]["error"], "failed")

    @patch("utils.office_export.download_file", return_value=BytesIO())
    def test_existing_file_uploads_only_pdf(self, download):
        result = export_uploaded_pdf("file-id", "demo.v2.DOCX", *self.args)
        self.assertEqual(json.loads(result)["file_path_download"], "demo.v2.pdf")
        download.assert_called_once_with("http://webui", "Bearer test", "file-id")
        self.assertEqual(self.upload.call_count, 1)
        self.assertEqual(self.upload.call_args.kwargs["file_type"], "pdf")
