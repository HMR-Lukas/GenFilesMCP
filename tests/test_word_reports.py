from io import BytesIO
import shutil
import subprocess
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree
from openpyxl import load_workbook
from PIL import Image
from pydantic import ValidationError

from utils.document_builder import build_docx_from_dict
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.office_export import convert_to_pdf
from utils.pydantic_models_arguments import WordEdit
from utils.pydantic_models_endpoints import DocxBodyElements
from utils.quality_comparison import compare_content
from utils.word_edit import edit_document


def build(elements, **settings):
    body = DocxBodyElements(file_name="Test", document_elements=elements, **settings)
    return build_docx_from_dict({"layout": body.layout, "sections": generate_word_template_body_check(body)},
                                BytesIO(), {}, "")


def chart(kind="column"):
    return {"chart": {"kind": kind, "categories": ["East", "West"], "title": "Orders",
                      "series": [{"name": "Units", "values": [40, 60]}], "show_values": True}}


def pdf_pages(doc):
    pdf = convert_to_pdf(doc, "docx")
    result = subprocess.check_output(["pdftotext", "-layout", "-", "-"], input=pdf.getvalue())
    return result.decode().strip().split("\f")


PDF = shutil.which("libreoffice") and shutil.which("pdftotext")


class ReportTests(unittest.TestCase):
    def test_native_data_and_chart_parts_survive_edit(self):
        elements = [{"paragraph": {"text": "Orders"}}] + [chart(k) for k in ("bar", "column", "line", "pie")]
        elements[1]["chart"]["categories"][0] = "=1+2"
        elements[1]["chart"]["series"].append({"name": "A & B", "values": [10, 20]})
        src = build(elements)
        result = edit_document(src, [WordEdit(index=0, text="Sales")])
        self.assertEqual(len(Document(result).inline_shapes), 4)
        with ZipFile(src) as before, ZipFile(result) as after:
            for i, kind in enumerate(("barChart", "barChart", "lineChart", "pieChart"), 1):
                name = f"word/charts/chart{i}.xml"
                self.assertEqual(before.read(name), after.read(name))
                root = etree.fromstring(after.read(name))
                self.assertIsNotNone(root.find(f".//{{*}}{kind}"))
                self.assertEqual(root.find(".//{*}autoUpdate").get("val"), "0")
                rel = etree.fromstring(after.read(f"word/charts/_rels/chart{i}.xml.rels"))[0]
                self.assertEqual(rel.get("Target"), f"../embeddings/data{i}.xlsx")
                workbook = f"word/embeddings/data{i}.xlsx"
                self.assertEqual(before.read(workbook), after.read(workbook))
                sheet = load_workbook(BytesIO(after.read(workbook))).active
                self.assertEqual(sheet["B3"].value, 60)
                if i == 1:
                    self.assertEqual(sheet["A2"].data_type, "s")
                    self.assertEqual(sheet["A2"].value, "=1+2")
                    self.assertEqual(sheet["C1"].value, "A & B")

    def test_missing_pdf_category_is_flagged(self):
        src = build([chart()])
        words = [("Orders", 0, 0), ("East", 1, 1)]
        report = compare_content([words], ["Carlito"], src, "docx")
        self.assertEqual(report["chart_labels"][0]["missing"], 1)
        self.assertIn("check_chart_labels", [w["code"] for w in report["warnings"]])
        words.append(("West", 2, 1))
        report = compare_content([words], ["Carlito"], src, "docx")
        self.assertEqual(report["chart_labels"][0]["missing"], 0)

    def test_invalid_chart_inputs(self):
        for kind, values in [("pie", [-1, 2]), ("pie", [0, 0]), ("bar", [1]), ("line", [1, float("inf")])]:
            data = chart(kind)
            data["chart"]["series"][0]["values"] = values
            with self.subTest(values=values), self.assertRaises(ValidationError):
                build([data])
        with self.assertRaisesRegex(ValidationError, "12 charts"):
            build([chart()] * 13)

    def test_layout_roles_and_explicit_classic(self):
        elements = [{"paragraph": {"text": "Text", "role": role}} for role in ["lead", "quote", "note"]]
        doc = Document(build(elements))
        self.assertEqual([p.style.name for p in doc.paragraphs], ["GenFiles Lead", "GenFiles Quote", "GenFiles Note"])
        self.assertTrue(doc.styles["GenFiles Quote"].font.italic)
        self.assertTrue(doc.styles["GenFiles Note"].element.xpath(".//w:pBdr/w:left"))
        self.assertTrue(doc.styles["Normal"].paragraph_format.widow_control)
        classic = Document(build([{"paragraph": {"text": "Regular"}}], layout={"preset": "classic"}))
        self.assertEqual(classic.paragraphs[0].runs[0].font.name, "Times New Roman")

    def test_auto_widths_prices_and_explicit_overrides(self):
        table = {"table_headers": ["Product", "Description", "Price"],
                 "table_rows": [["Tea", "Black tea from the hills of Assam", "3,90 €"]]}
        doc = Document(build([{"table": table}, {"table": {**table, "column_weights": [1, 1, 1],
            "repeat_header": False, "column_alignments": ["left"] * 3}}]))
        auto, fixed = doc.tables
        self.assertGreater(auto.columns[1].width, auto.columns[2].width)
        self.assertEqual(auto.cell(1, 2).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertEqual(fixed.cell(1, 2).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertAlmostEqual(fixed.columns[1].width.cm, fixed.columns[2].width.cm, places=2)
        self.assertFalse(fixed._tbl.xpath(".//w:tblHeader"))

    def test_crop_and_alt_text(self):
        picture = BytesIO()
        Image.new("RGB", (200, 100), "green").save(picture, "PNG")
        with patch("utils.document_builder.download_file", return_value=picture):
            doc = Document(build([{"image": {"id": "test", "alt_text": "Tea field", "fit": "cover",
                                             "width_cm": 4, "height_cm": 4}}]))
        shape = doc.inline_shapes[0]
        self.assertEqual(shape.width, shape.height)
        self.assertEqual(shape._inline.docPr.get("descr"), "Tea field")
        self.assertEqual(shape._inline.xpath(".//a:srcRect/@l"), ["25000"])

    @unittest.skipUnless(PDF, "PDF tools required")
    def test_chart_labels_are_visible_in_pdf(self):
        for kind in ("column", "bar", "line", "pie"):
            with self.subTest(kind=kind):
                page, = pdf_pages(build([chart(kind)]))
                for label in ("Orders", "East", "West", "40", "60"):
                    self.assertIn(label, page)

    @unittest.skipUnless(PDF, "PDF tools required")
    def test_multipage_table_keeps_headers_and_every_row(self):
        rows = [[f"Item{i:03}", "Whole coffee beans", f"{i},90"] for i in range(90)]
        pages = pdf_pages(build([{"table": {"table_headers": ["Product", "Description", "Price"],
                                            "table_rows": rows}}]))
        self.assertGreater(len(pages), 1)
        for page in pages:
            self.assertIn("Product", page)
            self.assertIn("Price", page)
        lines = "\n".join(pages).splitlines()
        for code, description, price in rows:
            matches = [line for line in lines if code in line]
            self.assertEqual(len(matches), 1)
            self.assertIn(description, matches[0])
            self.assertIn(price, matches[0])
