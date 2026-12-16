import unittest
from datetime import datetime
import shutil
import subprocess
from unittest.mock import patch
from openpyxl import load_workbook
from pydantic import ValidationError

from tools.excel_tool import build_excel, generate_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_read import ExcelError, inspect_excel, verify_excel
from utils.design_library import load_excel_design, SHARED
from utils.office_export import convert_to_pdf
from utils.pydantic_models_endpoints import GenerateExcelRequest, Sheet


def sales():
    return Sheet(name="Verkauf", title="Verkauf im Dezember", table_name="Verkaufsdaten",
                 headers=["Code", "Datum", "Artikel", "Stück", "Preis", "Rabatt"],
                 columns={"Code": {"type": "text"}, "Datum": {"type": "date"},
                          "Artikel": {"width": 22}, "Stück": {"type": "integer"},
                          "Preis": {"type": "currency", "currency": "EUR"},
                          "Rabatt": {"type": "percent", "decimals": 0}},
                 rows=[["00123", "2026-12-16", "Espresso", 3, 4.9, 0.15],
                       ["00124", None, "Kaffee aus Kolumbien mit besonders langem Namen", 0, None, 0]])


class GenerationTests(unittest.TestCase):
    def setUp(self):
        self.sheet = Sheet(name="Übersicht", headers=["Artikel", "Wert"],
                           rows=[["=1+1", None], ["00123", False], ["", 0], ["a\tb\nc", 1.25], [None, None]])
        self.style = resolve_excel(ExcelLayout(), {})

    def test_roundtrip(self):
        stream = build_excel([self.sheet], self.style)
        cells = inspect_excel(stream, "Übersicht", "A2:B6")["cells"]
        self.assertEqual([c["type"] for c in cells], ["text", "blank", "text", "boolean", "text",
                                                      "number", "text", "number", "blank", "blank"])
        self.assertEqual([c["value"] for c in cells], sum(self.sheet.rows, []))

    def test_native_table(self):
        stream = build_excel([sales(), self.sheet], self.style)
        ws = load_workbook(stream).active
        self.assertEqual(ws.tables["Verkaufsdaten"].autoFilter.ref, "A2:F4")
        self.assertIsNone(ws.auto_filter.ref)
        self.assertEqual(ws.freeze_panes, "A3")
        self.assertEqual(ws.print_title_rows, "$1:$2")
        self.assertEqual(ws["A3"].value, "00123")
        self.assertEqual(ws["B3"].value, datetime(2026, 12, 16))
        self.assertEqual(ws["D3"].number_format, "#,##0")
        self.assertEqual(ws["E3"].number_format, '#,##0.00 "€"')
        self.assertEqual(ws["F3"].number_format, "0%")
        self.assertEqual(ws["F3"].value, 0.15)
        self.assertTrue(ws["C4"].alignment.wrap_text)
        self.assertEqual(ws.column_dimensions["C"].width, 22)
        self.assertGreater(ws.row_dimensions[4].height, 30)
        self.assertEqual(inspect_excel(stream, "Verkauf", "B3")["cells"][0]["type"], "date_serial")

    def test_invalid_columns(self):
        for kind, value in [("integer", True), ("number", "1.5"), ("text", 123), ("date", "2025-02-29")]:
            with self.subTest(kind=kind), self.assertRaisesRegex(ValidationError, "Test!A3"):
                Sheet(name="Test", title="Titel", headers=["A"], columns={"A": {"type": kind}}, rows=[[value]])
        for options in [dict(table_name="A1"), dict(columns={"Missing": {}}),
                        dict(columns={"A": {"type": "percent", "currency": "USD"}})]:
            with self.assertRaises(ValidationError):
                Sheet(name="Test", headers=["A"], rows=[[1]], **options)
        with self.assertRaisesRegex(ValidationError, "Table names"):
            GenerateExcelRequest(file_name="Test", sheets=[sales(), sales().model_copy(update={"name": "Other"})])

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Requires PDF tools")
    def test_table_pdf(self):
        pdf = convert_to_pdf(build_excel([sales()], self.style), "xlsx").getvalue()
        content = subprocess.check_output(["pdftotext", "-", "-"], input=pdf).decode()
        for item in ["Verkauf im Dezember", "00123", "16.12.2026", "15%", "€", "Espresso"]:
            self.assertIn(item, content)
        self.assertNotIn("###", content)

    def test_design(self):
        style = resolve_excel(ExcelLayout(preset="modern", font_name="Custom", heading_font="Display",
                                          header_color="#123456", font_size=14), {})
        sheet = load_workbook(build_excel([self.sheet], style)).active
        self.assertEqual(sheet["A1"].font.name, "Display")
        self.assertEqual(sheet["B2"].font.name, "Custom")
        self.assertEqual(sheet["A3"].font.sz, 14)
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "FF123456")
        self.assertEqual(sheet["A2"].fill.patternType, "solid")
        self.assertTrue(sheet["A5"].alignment.wrap_text)
        self.assertFalse(sheet.sheet_view.showGridLines)
        self.assertEqual(sheet.auto_filter.ref, "A1:B6")
        self.assertEqual(sheet.print_title_rows, "$1:$1")

    @unittest.skipUnless((SHARED / "templates" / "Coffee.excel.json").exists(), "Custom library mounted")
    def test_coffee_template(self):
        style = load_excel_design(ExcelLayout(template_name="Coffee.excel.json"), {}, "")
        sheet = load_workbook(build_excel([self.sheet], style)).active
        self.assertEqual(sheet["A1"].font.name, "Caladea")
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "FF653920")
        self.assertEqual(sheet["A2"].font.name, "Carlito")

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdffonts"), "Requires Docker fonts and PDF tools")
    def test_pdf_fonts_and_content(self):
        layout = ExcelLayout(heading_font="Caladea", font_name="Carlito", preset="modern")
        style = load_excel_design(layout, {}, "")
        pdf = convert_to_pdf(build_excel([self.sheet], style), "xlsx").getvalue()
        names = subprocess.check_output(["pdffonts", "-"], input=pdf)
        self.assertIn(b"Caladea", names)
        self.assertIn(b"Carlito", names)
        content = subprocess.check_output(["pdftotext", "-", "-"], input=pdf)
        self.assertIn(b"00123", content)
        self.assertIn(b"=1+1", content)

    def test_reject_invalid_values(self):
        for headers, rows, address in [(["A\x01"], [], "A1"), (["A"], [["x\uffff"]], "A2"),
                                       (["A"], [[1234567890123456789]], "A2")]:
            with self.assertRaisesRegex(ValidationError, "Test!" + address):
                Sheet(name="Test", headers=headers, rows=rows)

    def test_no_upload_on_mismatch(self):
        stream = build_excel([self.sheet], self.style)
        self.sheet.rows[0][0] = "changed"
        with self.assertRaisesRegex(ExcelError, "Übersicht!A2"):
            verify_excel(stream, [self.sheet])
        with patch("tools.excel_tool.verify_excel", side_effect=ExcelError("Mismatch")), \
                patch("tools.excel_tool.publish_office") as publish, self.assertRaises(ExcelError):
            generate_excel([self.sheet], "test", {}, "", False, "")
        publish.assert_not_called()
