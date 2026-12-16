from io import BytesIO
import json
import shutil
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from PIL import Image

from tools.excel_tool import build_excel, generate_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_quality import improved, inspect_workbook, wider_copy
from utils.office_export import convert_to_pdf, publish_office
from utils.pdf_inspection import inspect_pdf
from utils.pydantic_models_endpoints import Sheet, ExcelDashboard


def saved(book):
    source = BytesIO()
    book.save(source)
    source.seek(0)
    return source


def words(*items):
    return [(s, 20, 20) for s in items]


class WorkbookChecks(unittest.TestCase):
    def test_keep_original_pair_when_retry_does_not_help(self):
        source = build_excel([Sheet(name="Data", headers=["EUR"], columns={"EUR": {"type": "currency", "width": 8}},
                                   rows=[[123456789.12]])], STYLE)
        report = inspect_workbook(source, [words("EUR", "###")], {"Data": [1]})
        first_pdf = BytesIO(b"first pdf")
        first_preview = BytesIO(b"first preview")
        with patch("utils.office_export.get_user_id", return_value="user"), \
                patch("utils.office_export.convert_to_pdf", side_effect=[first_pdf, BytesIO(b"second pdf")]), \
                patch("utils.office_export.inspect_pdf", side_effect=[(report, first_preview), (report, BytesIO())]), \
                patch("utils.office_export.upload_file", return_value=({"url": "preview"}, {})) as upload:
            result = json.loads(publish_office(source, "xlsx", "test", {"headers": {"authorization": "Bearer test"}},
                                               "test", False, "", "both", True, optimize_excel=True))
        self.assertFalse(result["quality"]["layout_adjustment"]["applied"])
        self.assertEqual([call.kwargs["file_data"] for call in upload.call_args_list],
                         [source, first_pdf, first_preview])

    def test_missing_sign_and_rejected_adjustments(self):
        book = Workbook()
        book.active["A1"] = -120
        src = saved(book)
        report = inspect_workbook(src, [words("120")], {"Sheet": [1]})
        self.assertEqual(report["sheets"][0]["missing_cells"], 1)
        self.assertFalse(improved(report, report))
        fixed = inspect_workbook(src, [words("-120")], {"Sheet": [1]})
        self.assertTrue(improved(report, fixed))
        fixed["warnings"].append({"code": "text_near_page_edge"})
        self.assertFalse(improved(report, fixed))
        self.assertFalse(improved(report, inspect_workbook(src, [words("-120")], {})))

    def test_cells_and_hidden_sheets(self):
        book = Workbook()
        ws = book.active
        ws.title = "Sales"
        ws.append(["Price", "Total"])
        ws.append([12.5, "=A2*2"])
        ws["A2"].number_format = '#,##0.00 "€"'
        ws["B3"] = "=#REF!"
        ws["C3"] = "#DIV/0!"
        ws["A4"] = "Excluded"
        ws.row_dimensions[4].hidden = True
        book.create_sheet("Private").sheet_state = "hidden"
        book["Private"]["A1"] = "Never printed"
        report = inspect_workbook(saved(book), [words("Price", "Total", "12.50", "€", "###")], {"Sales": [1]})
        codes = [item["code"] for item in report["warnings"]]
        self.assertIn("excel_overflow", codes)
        self.assertIn("broken_formula_reference", codes)
        self.assertIn("excel_cell_error", codes)
        self.assertEqual(codes.count("missing_formula_result"), 2)
        self.assertEqual(report["text"]["missing_tokens"], 0)
        self.assertEqual(report["sheets"][1]["visibility"], "hidden")

    def test_sheet_scoping_and_no_mapping(self):
        book = Workbook()
        book.active.title = "First"
        book.active["A1"] = "Missing"
        book.create_sheet("Second")["B2"] = "Another"
        src = saved(book)
        pages = [words("Another"), words("Missing")]
        report = inspect_workbook(src, pages, {"First": [1], "Second": [2]})
        self.assertEqual(report["text"]["missing_tokens"], 2)
        self.assertEqual(report["warnings"][0]["address"], "A1")
        for outline, complete in [({}, True), ({"First": [1]}, False)]:
            check = inspect_workbook(src, pages, outline, complete)
            self.assertFalse(check["warnings"])
            self.assertTrue(check["unverified"])

    def test_charts(self):
        book = Workbook()
        ws = book.active
        ws["A1"] = "Header"
        ws["B2"] = 5
        for col in (1, 2):
            chart = BarChart()
            chart.add_data(Reference(ws, min_col=col, min_row=2, max_row=2))
            chart.title = "Chart"
            ws.add_chart(chart, "D4")
        report = inspect_workbook(saved(book), [words("Header", "5")], {"Sheet": [1]})
        codes = [w["code"] for w in report["warnings"]]
        self.assertIn("empty_chart_series", codes)
        self.assertIn("possible_chart_overlap", codes)
        self.assertIn("chart_title_not_found", codes)


STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


@unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftohtml"), "Requires Docker")
class RenderChecks(unittest.TestCase):
    def test_dashboard_and_formula_results(self):
        data = Sheet(name="Monate 2026", title="Monatswerte", headers=["Monat", "Umsatz"],
                     columns={"Umsatz": {"type": "currency"}}, rows=[["Jan", 1234.5], ["Feb", 888]])
        config = ExcelDashboard(title="Umsatzbericht", source_sheet=data.name,
                    metrics=[{"label": "Summe", "column": "Umsatz"}],
                    charts=[dict(title="Verlauf", type="line", category="Monat", series=["Umsatz"]),
                            dict(title="Anteile", type="pie", category="Monat", series=["Umsatz"])])
        source = build_excel([data], STYLE, config)
        report, png = inspect_pdf(convert_to_pdf(source, "xlsx"), source, "xlsx")
        self.assertIn("sheets", report, report)
        self.assertEqual([s["pages"] for s in report["sheets"]], [[1], [2]], report)
        self.assertEqual(report["sheets"][0]["formula_results"], 1)
        self.assertEqual(report["sheets"][0]["charts"], 2)
        self.assertEqual(report["rasterized_pages"], [1, 2])
        self.assertEqual(Image.open(png).format, "PNG")
        self.assertFalse(report["warnings"], report)

    def test_sheet_previews(self):
        source = build_excel([Sheet(name=f"Sheet{i}", headers=["Item"], rows=[[f"Data{i}"]])
                              for i in range(7)], STYLE)
        report, _ = inspect_pdf(convert_to_pdf(source, "xlsx"), source, "xlsx")
        self.assertEqual(report["preview_pages"], list(range(1, 8)), report)
        self.assertEqual(report["rasterized_pages"], list(range(1, 8)))
        self.assertFalse(report["warnings"], report)

    def test_repair_only_generated_copy(self):
        data = Sheet(name="Data", headers=["EUR"], columns={"EUR": {"type": "currency", "width": 8}},
                     rows=[[123456789.12]])
        source = build_excel([data], STYLE)
        original = source.getvalue()
        report, _ = inspect_pdf(convert_to_pdf(source, "xlsx"), source, "xlsx")
        self.assertIn("excel_overflow", [w["code"] for w in report["warnings"]], report)
        self.assertIsNotNone(wider_copy(source, report))
        self.assertEqual(original, source.getvalue())
        with patch("utils.office_export.get_user_id", return_value="user"), \
             patch("utils.office_export.upload_file", return_value=({"url": "preview"}, {})) as upload:
            result = json.loads(generate_excel([data], "test", {"headers": {"authorization": "Bearer test"}},
                                                "test", False, "", "both", True))
        quality = result["quality"]
        self.assertTrue(quality["layout_adjustment"]["applied"], quality)
        self.assertFalse(quality["warnings"])
        self.assertEqual(upload.call_count, 3)
        workbook = load_workbook(upload.call_args_list[0].kwargs["file_data"])
        self.assertEqual(workbook.active["A2"].value, 123456789.12)
        self.assertGreater(workbook.active.column_dimensions["A"].width, 8)
