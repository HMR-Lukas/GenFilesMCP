from importlib import resources
import shutil
import unittest

from openpyxl import load_workbook
from pydantic import ValidationError

from tools.excel_tool import build_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_edit import edit_copy
from utils.excel_formulas import compile_formulas
from utils.excel_read import ExcelError, inspect_excel
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.pydantic_models_endpoints import (AppendExcelRows, ExcelChange, ExcelDashboard,
                                            GenerateExcelRequest, Sheet)

STYLE = resolve_excel(ExcelLayout(preset="budget"), {})


def example(name):
    path = resources.files("src").joinpath("excel_examples", name + ".json")
    return GenerateExcelRequest.model_validate_json(path.read_bytes())


def positioned():
    return Sheet(name="Sales", start="B4", table_name="Revenue", title="Transactions",
                 headers=["Item", "Net"], rows=[["Tea", 5], ["Coffee", 8]],
                 columns={"Item": {"choices": ["Tea", "Coffee"]}, "Net": {"total": "sum"}},
                 sections=[dict(range="B1:G2", text="Sales report", role="title")],
                 tables=[dict(start="F5", table_name="Costs", headers=["Net", "Total"],
                              columns={"Total": {"formula": "[Net]+C8", "total": "sum", "type": "currency"}},
                              rows=[[10, None], [20, None]])])


class LayoutTests(unittest.TestCase):
    def test_bad_positions(self):
        for options in [
            dict(start="A0"), dict(start="IV1"), dict(start="B10003"),
            dict(start="IV500"), dict(sections=[dict(range="B2:D4", text="Overlap")]),
            dict(styles=[dict(range="B2:B4", bold=True)]),
            dict(rules=[dict(range="B2", operator="between", thresholds=[20, 10])]),
            dict(rules=[dict(range="B2", operator="greaterThan", thresholds=["=1+1"])]),
            dict(tables=[dict(start="A2", table_name="More", headers=["A"], rows=[[3]])]),
        ]:
            with self.subTest(options=options), self.assertRaises(ValidationError):
                Sheet(name="Test", headers=["A", "B"], rows=[[1, 2]], **options)

    def test_duplicate_names_and_bounded_references(self):
        with self.assertRaisesRegex(ValidationError, "Table names"):
            GenerateExcelRequest(file_name="Test", sheets=[positioned(),
                Sheet(name="Other", table_name="costs", headers=["A"], rows=[[1]])])
        for expr in ["SUM(B6:F6)", "F5", "D6", "B1"]:
            spec = positioned()
            spec.tables[0].columns["Total"].formula = expr
            with self.subTest(expr=expr), self.assertRaisesRegex(ExcelError, "Sales!G6"):
                compile_formulas([spec])

    def test_merged_labels_and_styling(self):
        data = Sheet(name="Test", headers=["Value"], start="C4", rows=[[15], [20]],
                     sections=[dict(range="B1:D2", text="=1+2", role="section")],
                     styles=[dict(range="C5:C6", bold=True, italic=True, font_size=16, font_name="Carlito",
                                  align="center", fill="#123456", color="FFFFFF", border="all"),
                             dict(range="C6", bold=False)],
                     rules=[dict(range="C5:C6", operator="between", thresholds=[10, 16], fill="DEFADE"),
                            dict(range="C5:C6", operator="arrows", thresholds=[14, 18])])
        ws = load_workbook(build_excel([data], STYLE)).active
        self.assertIn("B1:D2", ws.merged_cells)
        self.assertEqual(ws["B1"].data_type, "s")
        self.assertEqual(ws["C5"].font.name, "Carlito")
        self.assertEqual(ws["C5"].font.sz, 16)
        self.assertTrue(ws["C5"].font.bold)
        self.assertFalse(ws["C6"].font.bold)
        self.assertEqual(ws["C6"].fill.fgColor.rgb, "FF123456")
        self.assertEqual(ws["C6"].alignment.horizontal, "center")
        self.assertEqual(ws["C5"].border.top.style, "thin")
        self.assertEqual(ws.auto_filter.ref, "C4:C6")
        rules = ws.conditional_formatting["C5:C6"]
        self.assertEqual(rules[0].operator, "between")
        self.assertEqual(rules[1].iconSet.iconSet, "3Arrows")

    def test_positioned_append_with_icons(self):
        data = Sheet(name="Test", headers=["Price"], start="C4", rows=[[12], [20]], table_name="Prices",
                     rules=[dict(range="C5:C6", operator="traffic_lights", thresholds=[10, 18], reverse=True)])
        src = build_excel([data], STYLE)
        updated, _ = edit_copy(src, [], AppendExcelRows(sheet="Test", table_name="Prices", rows=[[30]]))
        ws = load_workbook(updated).active
        self.assertEqual(ws.tables["Prices"].ref, "C4:C7")
        self.assertTrue(ws.conditional_formatting["C5:C7"][0].iconSet.reverse)

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_two_tables_dashboard_and_edit(self):
        dash = ExcelDashboard(title="Report", source_sheet="Sales",
                              metrics=[dict(label="Revenue", column="Net")],
                              charts=[dict(title="Sales", type="column", category="Item", series=["Net"])])
        design = resolve_excel(ExcelLayout(), {"preset": "budget", "chart_colors": ["#345678"]})
        src = build_excel([positioned()], design, dash)
        ws = load_workbook(src)["Sales"]
        self.assertEqual(ws.tables["Revenue"].ref, "B5:C8")
        self.assertEqual(ws.tables["Costs"].ref, "F5:G8")
        self.assertEqual(ws.tables["Costs"].autoFilter.ref, "F5:G7")
        self.assertEqual(str(ws.data_validations.dataValidation[0].sqref), "B6:B7")
        self.assertEqual(ws["G6"].value, "=F6+C8")
        self.assertEqual(load_workbook(src, data_only=True)["Sales"]["G8"].value, 56)
        chart = load_workbook(src).active._charts[0]
        self.assertEqual(chart.series[0].graphicalProperties.solidFill.srgbClr, "345678")
        self.assertEqual(inspect_excel(src)["sheets"][0]["charts"][0]["series"][0]["values"],
                         "'Sales'!$C$6:$C$7")
        updated, _ = edit_copy(src, [ExcelChange(sheet="Sales", range="C6", values=[[7]])])
        values = load_workbook(updated, data_only=True)
        self.assertEqual(values["Sales"]["G8"].value, 60)
        self.assertEqual(values.active["A3"].value, 15)

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftohtml"), "Requires Docker")
    def test_render_examples(self):
        for name in ("quote", "invoice", "budget", "project"):
            with self.subTest(name=name):
                req = example(name)
                src = build_excel(req.sheets, resolve_excel(req.layout, {}))
                if name in ("quote", "invoice"):
                    self.assertAlmostEqual(load_workbook(src, data_only=True).active["E16"].value, 2070.6)
                report, _ = inspect_pdf(convert_to_pdf(src, "xlsx"), src, "xlsx")
                self.assertEqual(report["preview_pages"], [1])
                self.assertEqual(report["sheets"][0]["missing_cells"], 0)
                self.assertFalse(report["warnings"])
