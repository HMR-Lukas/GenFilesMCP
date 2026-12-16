import shutil
import subprocess
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from pydantic import ValidationError

from tools.excel_tool import build_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_formulas import compile_formulas
from utils.excel_read import ExcelError, inspect_excel
from utils.office_export import convert_to_pdf
from utils.pydantic_models_endpoints import Sheet


def offer(price=4.90):
    return [
        Sheet(name="Eingaben", headers=["Artikel", "Preis"], rows=[["Tee", price]]),
        Sheet(name="Angebot", title="Angebot Dezember", table_name="Positionen", total_label="Gesamt",
              headers=["Artikel", "Menge", "Preis", "Rabatt", "Betrag"],
              columns={"Preis": {"type": "currency"}, "Menge": {"type": "integer", "total": "sum"},
                       "Rabatt": {"type": "percent"},
                       "Betrag": {"type": "currency", "formula": "ROUND([Menge]*[Preis]*(1-[Rabatt]),2)", "total": "sum"}},
              rows=[["Tee", 3, {"formula": "'Eingaben'!B2"}, 0, None], ["Kaffee", 2, 10, .15, None]]),
        Sheet(name="Statistik", headers=["Mittel", "Summe", "Prüfung", "Text"],
              rows=[[{"formula": "AVERAGE(Angebot!E3:E4)"}, {"formula": "SUM(Angebot!E3:E4)"},
                     {"formula": "IF(B2>30,1,0)"}, "=1+1"]])
    ]


STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


class FormulaTests(unittest.TestCase):
    def test_summary_diagnostics(self):
        sheet = Sheet(name="Zusammenfassung", headers=["A", "B"],
                      rows=[[1, 0]]*9 + [[2, {"formula": "IFERROR($A$2/B2,0)"}]])
        self.assertEqual(compile_formulas([sheet])["Zusammenfassung", "B11"], "=IFERROR($A$2/B2,0)")
        sheet.rows[-1][-1].formula = "SUMME(A2:A10)"
        with self.assertRaisesRegex(ExcelError, "Zusammenfassung!B11: Unsupported token 'SUMME'"):
            compile_formulas([sheet])

    def test_compiler(self):
        formulas = compile_formulas(offer())
        self.assertEqual(formulas["Angebot", "E3"], "=ROUND(B3*C3*(1-D3),2)")
        self.assertEqual(formulas["Angebot", "E5"], "=SUBTOTAL(109,E3:E4)")
        self.assertEqual(formulas["Statistik", "B2"], "=SUM('Angebot'!E3:E4)")

    def test_invalid_references(self):
        for expression in ["A2", "A1", "B2", "Sheet!A2", "SUM(A2:A3)", "XFE1", "[Unknown]",
                           "'[Other.xlsx]Data'!A2", "INDIRECT(A1)", "1;2", "1+", "SUM()"]:
            with self.subTest(expression=expression), self.assertRaisesRegex(ExcelError, "Test!A2"):
                compile_formulas([Sheet(name="Test", headers=["Test"], rows=[[{"formula": expression}]])])

    def test_no_overwrites(self):
        with self.assertRaises(ValidationError):
            Sheet(name="Test", headers=["Preis"], rows=[[7]], columns={"Preis": {"formula": "1+2"}})

    def test_missing_engine(self):
        with patch("utils.excel_calculation.recalculate_generated_excel", side_effect=RuntimeError):
            with self.assertRaisesRegex(ExcelError, "unavailable"):
                build_excel(offer(), STYLE)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_calculated_file(self):
        for price, amount in [(4.9, 14.7), (5.1, 15.3)]:
            stream = build_excel(offer(price), STYLE)
            sheet = load_workbook(stream)["Angebot"]
            self.assertEqual(sheet["E3"].value, "=ROUND(B3*C3*(1-D3),2)")
            table = sheet.tables["Positionen"]
            self.assertEqual(table.ref, "A2:E5")
            self.assertEqual(table.autoFilter.ref, "A2:E4")
            self.assertEqual(table.tableColumns[-1].totalsRowFunction, "sum")
            self.assertEqual(table.tableColumns[-1].calculatedColumnFormula.text, "ROUND(B3*C3*(1-D3),2)")
            data = load_workbook(stream, data_only=True)
            self.assertAlmostEqual(data["Angebot"]["E3"].value, amount)
            self.assertAlmostEqual(data["Angebot"]["E5"].value, amount+17)
            self.assertAlmostEqual(data["Statistik"]["A2"].value, (amount+17)/2)
            self.assertEqual(data["Statistik"]["C2"].value, 1)
            self.assertEqual(data["Statistik"]["D2"].value, "=1+1")
            result = inspect_excel(stream, "Angebot", "E5")["cells"][0]
            self.assertAlmostEqual(result["cached_value"], amount+17)
            pdf = convert_to_pdf(stream, "xlsx")
            text = subprocess.check_output(["pdftotext", "-", "-"], input=pdf.getvalue()).decode()
            self.assertIn(f"{amount+17:.2f}", text.replace(",", "."))
            self.assertNotIn("###", text)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_error_address(self):
        with self.assertRaisesRegex(ExcelError, "Test!A2"):
            build_excel([Sheet(name="Test", headers=["Ratio"], rows=[[{"formula": "1/0"}]])], STYLE)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_plain_range_aggregations(self):
        headers = ["Name", "Min", "Max", "Count", "Average", "Amount"]
        columns = {h: {"total": h.lower()} for h in headers[1:-1]}
        columns["Amount"] = {"formula": "[Max]*10000000000", "type": "currency", "total": "sum"}
        data = Sheet(name="Test", headers=headers, columns=columns, total_label="Total",
                     rows=[["A", 2, 4, 0, 7, None], ["B", 3, 5, None, 9, None]])
        ws = load_workbook(build_excel([data], STYLE), data_only=True).active
        self.assertEqual([cell.value for cell in ws[4]], ["Total", 2, 5, 1, 8, 90000000000])
        self.assertEqual(ws.auto_filter.ref, "A1:F3")
        self.assertGreater(ws.column_dimensions["F"].width, 16)
