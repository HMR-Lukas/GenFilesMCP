from datetime import datetime
from io import BytesIO
import shutil
import unittest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from openpyxl.worksheet.datavalidation import DataValidation

from tools.excel_tool import build_excel
from utils.excel_analysis import analyze_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_edit import edit_copy
from utils.excel_quality import inspect_workbook
from utils.excel_read import ExcelError
from utils.pydantic_models_endpoints import AnalyzeExcelRequest, ExcelChange, ExcelDashboard, Sheet

STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


def saved(book):
    source = BytesIO()
    book.save(source)
    source.seek(0)
    return source


def change(address, *values):
    return ExcelChange(sheet="Sheet", range=address, values=[list(values)])


class ExcelIntegrityTests(unittest.TestCase):
    def test_dropdown_multiple_ranges(self):
        book = Workbook()
        ws = book.active
        ws.append(["Nord", "frei", "Nord"])
        rule = DataValidation(type="list", formula1='"Nord,Süd"', sqref="A1 C1")
        ws.add_data_validation(rule)
        src = saved(book)
        for value in ["West", None, {"formula": "1+2"}]:
            with self.assertRaisesRegex(ExcelError, "Sheet!C1"):
                edit_copy(src, [change("A1:C1", "Süd", "West", value)])
        result, _ = edit_copy(src, [change("A1:C1", "Süd", "West", "Süd")])
        self.assertEqual(list(load_workbook(result).active.values), [("Süd", "West", "Süd")])
        rule.formula1 = "$D$1:$D$3"
        with self.assertRaisesRegex(ExcelError, "literal dropdown"):
            edit_copy(saved(book), [change("A1", "Nord")])

    def test_native_dates_and_text(self):
        for epoch in (WINDOWS_EPOCH, MAC_EPOCH):
            book = Workbook()
            book.epoch = epoch
            ws = book.active
            ws.append([datetime(2025, 1, 1), "002"])
            ws["A1"].number_format = "dd.mm.yyyy"
            ws["B1"].number_format = "@"
            src = saved(book)
            result, _ = edit_copy(src, [change("A1:B1", "2026-02-01", "001")])
            sheet = load_workbook(result).active
            self.assertEqual(sheet["A1"].value, datetime(2026, 2, 1))
            self.assertEqual(sheet["A1"].number_format, "dd.mm.yyyy")
            self.assertEqual(sheet["B1"].value, "001")
            cleared, _ = edit_copy(src, [change("A1", None)])
            self.assertIsNone(load_workbook(cleared).active["A1"].value)
            for value in ("2026-02-29", 45000, "20260201"):
                with self.assertRaisesRegex(ExcelError, "YYYY-MM-DD"):
                    edit_copy(src, [change("A1", value)])

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_date_arithmetic(self):
        book = Workbook()
        book.active.append([datetime(2026, 1, 1), datetime(2026, 1, 2), "=B1-A1"])
        result, _ = edit_copy(saved(book), [change("B1", "2026-02-01")])
        self.assertEqual(load_workbook(result, data_only=True).active["C1"].value, 31)

    def test_totals_and_literal_labels(self):
        book = Workbook()
        ws = book.active
        ws.append(["Artikel", "Preis"])
        ws.append(["Tee", 5])
        ws.append(["Gesamt", 10])
        ws.append(["Summe", "=SUBTOTAL(109,$B$2:$B$3)"])
        src = saved(book)
        query = AnalyzeExcelRequest(file_id="id", sheet="Sheet", range="A1:B4", column="Preis")
        with self.assertRaisesRegex(ExcelError, "A1:B3"):
            analyze_excel(src, query)
        result = analyze_excel(src, query.model_copy(update={"range": "A1:B3"}))
        self.assertEqual(result["groups"][0]["sum"], 15)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_native_total_in_streamed_analysis(self):
        data = Sheet(name="Sheet", headers=["Item", "Price"], table_name="Offers",
                     columns={"Price": {"total": "sum"}}, rows=[["Tea", 5], ["Coffee", 10]])
        query = AnalyzeExcelRequest(file_id="id", sheet="Sheet", range="A1:B4", column="Price")
        with self.assertRaisesRegex(ExcelError, "native totals"):
            analyze_excel(build_excel([data], STYLE), query)

    def test_stream_large_sheet(self):
        book = Workbook(write_only=True)
        ws = book.create_sheet("Sheet")
        ws.append(["Anzahl"] + [str(i) for i in range(9)])
        for i in range(8000):
            ws.append([i] + ["Lagerartikel"] * 9)
        src = saved(book)
        with ZipFile(src) as archive:
            self.assertGreater(archive.getinfo("xl/worksheets/sheet1.xml").file_size, 4 * 1024**2)
        query = AnalyzeExcelRequest(file_id="id", sheet="Sheet", range="A1:A8001", column="Anzahl")
        self.assertEqual(analyze_excel(src, query)["groups"][0]["sum"], 31996000)

    def test_swapped_pdf_and_ambiguous_keys(self):
        book = Workbook()
        ws = book.active
        ws.append(["Tee", 5])
        ws.append(["Kaffee", -5])
        pdf = [[("Tee", 10, 10), ("-5", 80, 11), ("Kaffee", 10, 30), ("5", 80, 30)]]
        report = inspect_workbook(saved(book), pdf, {"Sheet": [1]})
        self.assertEqual([w["address"] for w in report["warnings"]], ["B1", "B2"])
        self.assertEqual(report["sheets"][0]["row_values_checked"], 2)
        ws["A2"] = "Tee"
        pdf[0][2] = ("Tee", 10, 30)
        report = inspect_workbook(saved(book), pdf, {"Sheet": [1]})
        self.assertIn("ambiguous_pdf_rows", report["unverified"])
        self.assertFalse(report["warnings"])

    def test_monthly_chart_axis(self):
        data = Sheet(name="Sheet", headers=["Date", "Profit"], columns={"Date": {"type": "date"}},
                     rows=[["2026-01-01", 100], ["2026-02-01", -50]])
        dashboard = ExcelDashboard(title="Report", source_sheet="Sheet",
            charts=[dict(title="Profit", type="line", category="Date", series=["Profit"])])
        chart = load_workbook(build_excel([data], STYLE, dashboard)).active._charts[0]
        self.assertEqual(chart.x_axis.tickLblPos, "low")
        self.assertEqual(chart.x_axis.numFmt.formatCode, "mmm yy")
        self.assertEqual(chart.series[0].cat.numRef.f, "'Sheet'!$A$2:$A$3")
