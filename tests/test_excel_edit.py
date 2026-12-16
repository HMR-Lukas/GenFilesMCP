from io import BytesIO
import shutil
import unittest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from tools.excel_tool import build_excel
from utils.excel_edit import edit_copy, Package, compare_packages
from utils.excel_read import ExcelError, inspect_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.pydantic_models_endpoints import ExcelChange, Sheet


def template():
    doc = Workbook()
    sheet = doc.active
    sheet.title = "Daten"
    sheet["A1"] = "Preis"
    sheet["A1"].font = Font(name="Carlito", bold=True)
    sheet["A2"] = "{{Preis}}"
    sheet["B2"] = 42
    sheet["C3"] = 10
    sheet.merge_cells("A4:B4")
    sheet["A4"] = "Hinweis"
    doc.create_sheet("Intern").protection.sheet = True
    buf = BytesIO()
    doc.save(buf)
    return buf


def change(address, values=None, **options):
    return ExcelChange(sheet="Daten", range=address, values=values, **options)


class ExcelEditTests(unittest.TestCase):
    def test_literal_and_style(self):
        src = template()
        original = src.getvalue()
        output, report = edit_copy(src, [change("A2:B3", [["=1+1", None], [False, 0]]),
                                         change("C3", copy_style_from="A1")])
        self.assertEqual(original, src.getvalue())
        sheet = load_workbook(output).active
        self.assertEqual(sheet["A2"].data_type, "s")
        self.assertIsNone(sheet["B2"].value)
        self.assertIs(sheet["A3"].value, False)
        self.assertEqual(sheet["B3"].value, 0)
        self.assertTrue(sheet["C3"].font.bold)
        self.assertEqual(sheet["C3"].value, 10)
        self.assertEqual(report["change_count"], 5)
        self.assertEqual(report["changed_parts"], ["xl/worksheets/sheet1.xml"])
        with ZipFile(src) as before, ZipFile(output) as after:
            for path in before.namelist():
                if path != "xl/worksheets/sheet1.xml":
                    self.assertEqual(before.read(path), after.read(path))
        self.assertEqual(compare_packages(Package(src), Package(output))["change_count"], 5)

    def test_block_invalid_edits(self):
        for changes in [[change("B4", [[2]])], [change("A2", [[1]]), change("A2", [[2]])],
                        [change("A2:B2", [[2]])], [change("C3", [[{"formula": "C3"}]])],
                        [change("A2", [[{"formula": "UNKNOWN(B2)"}]])],
                        [ExcelChange(sheet="Intern", range="A1", values=[[5]])]]:
            with self.subTest(changes=changes), self.assertRaises(ExcelError):
                edit_copy(template(), changes)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_recalculated_copy(self):
        sheets = [Sheet(name="Daten", headers=["Artikel", "Preis"], rows=[["Tee", 4.9]]),
                  Sheet(name="Angebot", table_name="Positionen", headers=["Menge", "Preis", "Betrag"],
                        columns={"Betrag": {"formula": "[Menge]*[Preis]", "total": "sum"}},
                        rows=[[3, {"formula": "Daten!B2"}, None]])]
        src = build_excel(sheets, resolve_excel(ExcelLayout(), {}))
        output, diff = edit_copy(src, [change("B2", [[5.1]])])
        self.assertEqual(diff["change_count"], 4)
        self.assertAlmostEqual(load_workbook(src, data_only=True)["Angebot"]["C3"].value, 14.7)
        self.assertAlmostEqual(load_workbook(output, data_only=True)["Angebot"]["C3"].value, 15.3)
        self.assertEqual(load_workbook(output)["Angebot"]["C2"].value, "=A2*B2")
        self.assertEqual(inspect_excel(output)["sheets"][1]["tables"][0]["range"], "A1:C3")
        with self.assertRaises(ExcelError):
            edit_copy(src, [ExcelChange(sheet="Angebot", range="C2", values=[[9]])])

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_formula_edit(self):
        output, _ = edit_copy(template(), [change("A2", [[{"formula": "IFERROR($B$2/2,0)"}]])])
        self.assertEqual(load_workbook(output, data_only=True).active["A2"].value, 21)
