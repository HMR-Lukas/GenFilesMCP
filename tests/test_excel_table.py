from datetime import datetime
from io import BytesIO
import shutil
import unittest

from openpyxl import load_workbook
from pydantic import ValidationError

from tools.excel_tool import build_excel
from utils.excel_design import ExcelLayout, resolve_excel
from utils.excel_edit import edit_copy
from utils.excel_read import ExcelError, inspect_excel
from utils.pydantic_models_endpoints import AppendExcelRows, EditExcelRequest, Sheet


STYLE = resolve_excel(ExcelLayout(preset="modern"), {})


def append(rows):
    return AppendExcelRows(sheet="Verkauf 2026", table_name="Verkauf", rows=rows)


def sales():
    return Sheet(name="Verkauf 2026", title="Umsatz", table_name="Verkauf",
                 headers=["Artikel", "Datum", "Preis"], columns={"Datum": {"type": "date"},
                 "Preis": {"type": "currency"}}, rows=[["Tee", "2026-01-03", 2], ["Kaffee", "2026-01-04", 5]])


class TableExpansionTests(unittest.TestCase):
    def test_append_styles_and_dates(self):
        src = build_excel([sales()], STYLE)
        original = src.getvalue()
        result, report = edit_copy(src, [], append([["=1+1", "2026-02-01", 4], ["Saft", "2026-02-02", 6]]))
        self.assertEqual(original, src.getvalue())
        ws = load_workbook(result).active
        self.assertEqual(ws.tables["Verkauf"].ref, "A2:C6")
        self.assertEqual(ws.tables["Verkauf"].autoFilter.ref, "A2:C6")
        self.assertEqual(ws["A5"].data_type, "s")
        self.assertEqual(ws["B5"].value, datetime(2026, 2, 1))
        self.assertEqual(ws["C5"].style_id, ws["C3"].style_id)
        self.assertEqual(ws["C6"].style_id, ws["C4"].style_id)
        self.assertEqual(report["table_expansion"]["rows_added"], 2)
        self.assertEqual(report["changed_parts"], ["xl/tables/table1.xml", "xl/worksheets/sheet1.xml"])

    @unittest.skipUnless(shutil.which("libreoffice"), "Requires LibreOffice")
    def test_append_formula_rows_move_totals_and_update_summary(self):
        data = sales()
        data = Sheet(**{**data.model_dump(), "headers": [*data.headers, "Menge", "Betrag"],
                        "total_label": "Gesamt", "rows": [r+[2, None] for r in data.rows],
                        "columns": {**data.columns, "Betrag": {"type": "currency", "formula": "[Preis]*[Menge]",
                                                               "total": "sum"}}})
        summary = Sheet(name="Übersicht", headers=["Summe", "Gesamt", "Erste"],
                        rows=[[{"formula": "SUM('Verkauf 2026'!$E$3:$E$4)"},
                               {"formula": "'Verkauf 2026'!E5"}, {"formula": "'Verkauf 2026'!E3"}]])
        src = build_excel([data, summary], STYLE)
        detail = inspect_excel(src)["sheets"][0]["table_details"][0]
        self.assertEqual(detail["calculated_columns"], ["Betrag"])
        self.assertEqual(detail["totals_rows"], 1)
        result, report = edit_copy(src, [], append([["Saft", "2026-03-01", 3, 5, None]]))
        wb = load_workbook(result)
        ws = wb.active
        self.assertEqual(ws.tables["Verkauf"].ref, "A2:E6")
        self.assertEqual(ws.tables["Verkauf"].autoFilter.ref, "A2:E5")
        self.assertEqual(ws["E5"].value, "=C5*D5")
        self.assertEqual(ws["E6"].value, "=SUBTOTAL(109,E3:E5)")
        self.assertEqual(ws["A6"].value, "Gesamt")
        self.assertEqual(wb["Übersicht"]["A2"].value, "=SUM('Verkauf 2026'!$E$3:$E$5)")
        self.assertEqual(wb["Übersicht"]["B2"].value, "='Verkauf 2026'!E6")
        self.assertEqual(report["table_expansion"]["adjusted_formula_count"], 3)
        values = load_workbook(result, data_only=True)
        self.assertEqual(values.active["E6"].value, 29)
        self.assertEqual([cell.value for cell in values["Übersicht"][2]], [29, 29, 4])
        with self.assertRaisesRegex(ExcelError, "null"):
            edit_copy(src, [], append([["Saft", "2026-03-01", 3, 5, 15]]))

    def test_reject_invalid_append(self):
        src = build_excel([sales()], STYLE)
        for rows in [[["wrong width"]], [["Tee", "2026-02-30", 5]], [["Tee", None, "5 €"]], [["Tee", None, 2]]*334]:
            with self.assertRaises(ExcelError):
                edit_copy(src, [], append(rows))
        with self.assertRaises(ValidationError):
            EditExcelRequest(file_id="file", file_name="a.xlsx", expected_version="a"*64,
                             changes=[{"sheet": "A", "range": "A1", "values": [[2]]}],
                             append_rows=append([[1, 2, 3]]))

    def test_existing_content_and_protection(self):
        for protected in (True, False):
            book = load_workbook(build_excel([sales()], STYLE))
            if protected:
                book.active.protection.sheet = True
            else:
                book.active["A5"] = "Hinweis"
            stream = BytesIO()
            book.save(stream)
            original = stream.getvalue()
            with self.assertRaisesRegex(ExcelError, "unprotected table"):
                edit_copy(stream, [], append([["Saft", "2026-02-02", 6]]))
            self.assertEqual(stream.getvalue(), original)
