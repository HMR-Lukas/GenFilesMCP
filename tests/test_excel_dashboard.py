import shutil
import subprocess
import unittest
from pydantic import ValidationError

from openpyxl import load_workbook
from utils.excel_analysis import analyze_excel
from utils.excel_edit import edit_copy
from tools.excel_tool import build_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_read import ExcelError, inspect_excel
from utils.office_export import convert_to_pdf
from utils.pydantic_models_endpoints import AnalyzeExcelRequest, AppendExcelRows, ExcelDashboard, Sheet

STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


def sales():
    return Sheet(name="Monate 2026", title="Monatswerte", table_name="Monatswerte",
                 headers=["Monat", "Umsatz", "Kosten", "Ergebnis"],
                 columns={"Umsatz": {"type": "currency", "total": "sum"},
                          "Kosten": {"type": "currency"},
                          "Ergebnis": {"type": "currency", "formula": "[Umsatz]-[Kosten]"}},
                 rows=[[m, u, k, None] for m, u, k in [
                     ("Jan", 12000, 8000), ("Feb", 15500, 8500), ("Mrz", 14300, 7600),
                     ("Apr", 17800, 9400), ("Mai", 19200, 10200), ("Jun", 20900, 11700)]])


def dashboard():
    return ExcelDashboard(source_sheet="Monate 2026", title="Vertriebsbericht   /   1. Halbjahr 2026",
        metrics=[{"label": "Umsatz", "column": "Umsatz"}, {"label": "Kosten", "column": "Kosten"},
                 {"label": "Ergebnis", "column": "Ergebnis"}],
        charts=[{"type": "column", "title": "Umsatz und Kosten", "category": "Monat", "series": ["Umsatz", "Kosten"]},
                {"type": "line", "title": "Ergebnis pro Monat", "category": "Monat", "series": ["Ergebnis"]}])


class DashboardTests(unittest.TestCase):
    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_metrics_and_charts(self):
        stream = build_excel([sales()], STYLE, dashboard())
        book = load_workbook(stream)
        self.assertEqual(book.sheetnames, ["Dashboard", "Monate 2026"])
        self.assertEqual(book.active["A3"].value, "=SUM('Monate 2026'!B3:B8)")
        self.assertEqual(len(book.active._charts), 2)
        charts = inspect_excel(stream)["sheets"][0]["charts"]
        self.assertEqual([c["type"] for c in charts], ["column", "line"])
        self.assertEqual(charts[1]["title"], "Ergebnis pro Monat")
        self.assertEqual(charts[1]["series"][0]["values"], "'Monate 2026'!$D$3:$D$8")
        self.assertEqual(book.active._charts[1].series[0].val.numRef.f, "'Monate 2026'!$D$3:$D$8")
        values = load_workbook(stream, data_only=True)
        self.assertEqual(values.active["A3"].value, 99700)
        self.assertEqual(values.active["B3"].value, 55400)
        self.assertEqual(values.active["C3"].value, 44300)
        report = analyze_excel(stream, AnalyzeExcelRequest(file_id="id", sheet="Monate 2026",
                               range="A2:D8", column="Ergebnis"))
        self.assertEqual(report["groups"][0]["sum"], 44300)
        self.assertEqual(report["cached_cells"], 6)
        self.assertTrue(report["warnings"])
        pdf = convert_to_pdf(stream, "xlsx")
        page = subprocess.check_output(["pdftotext", "-f", "1", "-l", "1", "-", "-"], input=pdf.getvalue()).decode()
        for label in ["Vertriebsbericht", "Umsatz und Kosten", "Ergebnis pro Monat", "Jan", "Jun"]:
            self.assertIn(label, page)
        self.assertNotIn("###", page)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_append_extends_chart_rules_and_metrics(self):
        data = sales()
        data.columns["Umsatz"].highlight = "color_scale"
        stream = build_excel([data], STYLE, dashboard())
        operation = AppendExcelRows(sheet=data.name, table_name=data.table_name, rows=[["Jul", 14000, 7000, None]])
        updated, report = edit_copy(stream, [], operation)
        self.assertEqual(report["table_expansion"]["adjusted_chart_count"], 2)
        book = load_workbook(updated)
        self.assertEqual(book.active._charts[0].series[0].cat.strRef.f, "'Monate 2026'!$A$3:$A$9")
        self.assertEqual(book.active._charts[1].series[0].val.numRef.f, "'Monate 2026'!$D$3:$D$9")
        self.assertEqual(book["Monate 2026"].conditional_formatting["B3:B9"][0].type, "colorScale")
        self.assertEqual(load_workbook(updated, data_only=True).active["C3"].value, 51300)

    def test_chart_only(self):
        data = Sheet(name="Sales", headers=["Item", "Price"], rows=[["Tea", 5], ["Coffee", 4]])
        for kind in ["pie", "bar"]:
            config = ExcelDashboard(title="Prices", source_sheet="Sales",
                charts=[dict(type=kind, title="Items", category="Item", series=["Price"])])
            stream = build_excel([data], STYLE, config)
            self.assertEqual(len(load_workbook(stream).active._charts), 1)

    def test_invalid_series(self):
        config = dashboard()
        config.charts[0].series = ["Missing"]
        with self.assertRaises(ExcelError):
            build_excel([sales()], STYLE, config)

    def test_monthly_analysis_and_rules(self):
        data = Sheet(name="Sales", headers=["Date", "Region", "Sales"],
                     columns={"Date": {"type": "date"}, "Region": {"choices": ["North", "South"]},
                              "Sales": {"highlight": "data_bar"}},
                     rows=[["2026-02-01", "North", 20], ["2026-01-03", "North", 0],
                           ["2026-01-10", "North", 12], ["2026-01-11", "South", 99],
                           ["2026-01-12", "North", None], ["2026-02-13", "North", "unknown"]])
        stream = build_excel([data], STYLE)
        ws = load_workbook(stream).active
        self.assertEqual(str(ws.data_validations.dataValidation[0].sqref), "B2:B7")
        self.assertEqual(ws.conditional_formatting["C2:C7"][0].type, "dataBar")
        query = AnalyzeExcelRequest(file_id="file", sheet="Sales", range="A1:C7", column="Sales",
                                    group_by="Date", by_month=True, filters={"Region": "North"})
        report = analyze_excel(stream, query)
        self.assertEqual((report["rows_scanned"], report["rows_matched"]), (6, 5))
        jan, feb = report["groups"]
        self.assertEqual(jan, dict(group="2026-01", rows=3, missing=1, non_numeric=0,
                                   sum=12, count=2, average=6, min=0, max=12))
        self.assertEqual(feb["non_numeric"], 1)
        self.assertEqual(feb["sum"], 20)
        with self.assertRaises(ExcelError):
            analyze_excel(stream, query.model_copy(update={"column": "Typo"}))
        with self.assertRaises(ValidationError):
            Sheet(name="Sales", headers=["A"], columns={"A": {"choices": ["Yes", "No"]}}, rows=[["Maybe"]])
