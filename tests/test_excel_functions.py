"""Exercise the same expressions during creation, edits and native table expansion."""
from datetime import date, datetime
import shutil
import unittest

from openpyxl import load_workbook

from tools.excel_tool import build_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_edit import edit_copy
from utils.excel_formulas import compile_formulas
from utils.excel_read import ExcelError, inspect_excel
from utils.pydantic_models_endpoints import AppendExcelRows, ExcelChange, ExcelDashboard, Sheet

STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


def report(*expressions):
    return Sheet(name="Report", headers=["Region", "Item", "Amount", "Result"],
                 rows=[[region, item, amount, {"formula": expressions[i]} if i < len(expressions) else None]
                       for i, (region, item, amount) in enumerate(
                           [["East", "Tea", 5], ["East", "Coffee", 10], ["West", "Juice", 15]]
                           + [[None]*3]*max(0, len(expressions)-3))])


class FunctionChecks(unittest.TestCase):
    def test_reject_unsafe_and_malformed(self):
        for expression, message in [
            ("SUMIFS(C2:C4,A2:A3,1)", "equally sized"),
            ("COUNTIFS(A2:A4,1,B2:B4)", "pairs"),
            ("COUNTIF(A2:A4)", "expects"), ("YEAR()", "expects"), ("TODAY(1)", "expects"),
            ("VLOOKUP(1,A2:C4,4,FALSE)", "column number"),
            ("MATCH(1,A2:A4,1)", "exact"), ("XLOOKUP(1,A2:A4,C2:C4,0,1)", "exact"),
            ("INDEX(A2:B4,2)", "two-dimensional"),
            ("SUMMEWENN(A2:A4,1)", "Use SUMIF"), ("IF(1;1;0)", "commas"),
            ('IF(TRUE,1,WEBSERVICE("url"))', "Unsupported"),
            ('COUNTIF(A2:A4,INDIRECT("B2"))', "Unsupported"),
            ('SUMIF(A2:A4,"East",D2:D4)', "Circular"), ("RUNNING_SUM([Result])", "Circular"),
            ("SUMIF(A2:A4,1,Other!C2:C4)", "Unknown sheet"),
        ]:
            with self.subTest(expression=expression), self.assertRaisesRegex(ExcelError, message):
                compile_formulas([report(expression)])

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_conditional_functions(self):
        src = build_excel([report('SUMIF(A2:A4,"East",C2:C4)', 'COUNTIF(C2:C4,">="&C3)',
                                  'AVERAGEIF(A2:A4,A2,C2:C4)',
                                  'SUMIFS(C2:C4,A2:A4,"East",C2:C4,">5")',
                                  'COUNTIFS(A2:A4,"East",C2:C4,"<=10")',
                                  'AVERAGEIFS(C2:C4,A2:A4,"East",C2:C4,"<10")',
                                  'IF(AND(C2>0,OR(A2="East",A2="North"),NOT(C3=0)),1,0)',
                                  'AND(C2>0,C3=10)', 'NOT(C4>0)', 'IF(C2>0,"OK","Check")')], STYLE)
        values = [c.value for c in load_workbook(src, data_only=True).active["D"][1:]]
        self.assertEqual(values, [15, 2, 7.5, 10, 2, 5, 1, True, False, "OK"])
        self.assertIs(values[7], True)
        self.assertIs(values[8], False)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_lookups_and_edits(self):
        src = build_excel([report('VLOOKUP("Coffee",B2:C4,2,FALSE)',
                                  'XLOOKUP("West",A2:A4,B2:B4,"missing")',
                                  'INDEX(C2:C4,MATCH("Juice",B2:B4,0))',
                                  'XLOOKUP("None",A2:A4,C2:C4,0)',
                                  'XLOOKUP("Coffee",A3:C3,A2:C2)')], STYLE)
        sheet = load_workbook(src, data_only=True).active
        self.assertEqual([c.value for c in sheet["D"][1:]], [10, "Juice", 15, 0, "Tea"])
        self.assertIn("INDEX(", load_workbook(src).active["D3"].value)
        edited, _ = edit_copy(src, [ExcelChange(sheet="Report", range="B4:C4", values=[["Milk", 20]]),
                                    ExcelChange(sheet="Report", range="D4",
                                                values=[[{"formula": 'XLOOKUP("Milk",B2:B4,C2:C4)'}]])])
        self.assertEqual(load_workbook(edited, data_only=True).active["D3"].value, "Milk")
        self.assertEqual(load_workbook(edited, data_only=True).active["D4"].value, 20)
        self.assertIn("INDEX(", load_workbook(edited).active["D4"].value)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_dates_and_percent(self):
        data = Sheet(name="Data", headers=["Start", "Year", "Month", "Today", "Change", "Label"],
                     columns={"Start": {"type": "date"}, "Today": {"type": "date"},
                              "Change": {"type": "percent"}, "Label": {"type": "text"}},
                     rows=[[{"formula": "DATE(2024,2,29)"}, {"formula": "YEAR(A2)"}, {"formula": "MONTH(A2)"},
                            {"formula": "TODAY()"}, {"formula": "IFERROR(PERCENT_CHANGE(120,100),0)"},
                            {"formula": 'IF(DAY(A2)=29,"Leap","Other")'}]])
        src = build_excel([data], STYLE)
        row = list(load_workbook(src, data_only=True).active.values)[1]
        self.assertEqual(row[:3], (datetime(2024, 2, 29), 2024, 2))
        self.assertLessEqual(abs((row[3].date()-date.today()).days), 1)
        self.assertAlmostEqual(row[4], .2)
        self.assertEqual(row[5], "Leap")
        self.assertEqual(inspect_excel(src, "Data", "A2")["cells"][0]["cached_type"], "date_serial")

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_empty_text_and_literal_criteria(self):
        src = build_excel([report('IF(C2=5,"","other")', 'COUNTIF(A2:A4,"East")',
                                  'IF(TRUE,"A2:A4","other")')], STYLE)
        cells = inspect_excel(src, "Report", "D2:D4")["cells"]
        self.assertEqual([c["cached_value"] for c in cells], ["", 2, "A2:A4"])
        self.assertEqual(cells[0]["cached_type"], "text")

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_exact_lookup_keys(self):
        data = Sheet(name="Codes", headers=["Code", "Value", "Found"],
                     rows=[["ABC", 1, {"formula": 'XLOOKUP("A*",A2:A4,B2:B4)'}],
                           ["A*", 2, {"formula": "XLOOKUP(A3,A2:A4,B2:B4)"}],
                           [12, 3, {"formula": "XLOOKUP(A4,A2:A4,B2:B4)"}]])
        src = build_excel([data], STYLE)
        self.assertEqual([c.value for c in load_workbook(src, data_only=True).active["C"][1:]], [2, 2, 3])
        updated, _ = edit_copy(src, [ExcelChange(sheet="Codes", range="B3", values=[[5]])])
        self.assertEqual(load_workbook(updated, data_only=True).active["C3"].value, 5)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_reject_text_as_dashboard_series(self):
        data = report('IF(C2>0,"yes","no")')
        dashboard = ExcelDashboard(source_sheet="Report", title="Review",
                                   metrics=[{"label": "Sum", "column": "Result"}],
                                   charts=[dict(title="Totals", type="column", category="Item", series=["Result"])])
        with self.assertRaisesRegex(ExcelError, "numeric result at Report!D2"):
            build_excel([data], STYLE, dashboard)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_percentage_change_and_division_hint(self):
        src = build_excel([report("PERCENT_CHANGE(C2,C3)", "IFERROR(PERCENT_CHANGE(C2,0),0)",
                                  "C3*20%")], STYLE)
        self.assertEqual([c.value for c in load_workbook(src, data_only=True).active["D"][1:]], [-.5, 0, 2])
        with self.assertRaisesRegex(ExcelError, "Report!D2.*IFERROR"):
            build_excel([report("PERCENT_CHANGE(C2,0)")], STYLE)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_running_sum_append(self):
        data = Sheet(name="Sales", headers=["Amount", "Running"], table_name="Orders",
                     columns={"Running": {"formula": "RUNNING_SUM([Amount])"}},
                     rows=[[5, None], [10, None], [-3, None]])
        summary = Sheet(name="Summary", headers=["Total"], rows=[
            [{"formula": 'SUMIF(Sales!A2:A4,">0")'}]])
        src = build_excel([data, summary], STYLE)
        updated, _ = edit_copy(src, [], AppendExcelRows(sheet="Sales", table_name="Orders", rows=[[7, None]]))
        book = load_workbook(updated, data_only=True)
        self.assertEqual([c.value for c in book.active["B"][1:]], [5, 15, 12, 19])
        self.assertEqual(book["Summary"]["A2"].value, 22)
        self.assertEqual(load_workbook(updated).active["B5"].value, "=SUM($A$2:A5)")
