from datetime import date
from hashlib import sha256
from io import BytesIO
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from utils.excel_read import ExcelError, inspect_excel


def sample():
    book = Workbook()
    sheet = book.active
    sheet.title = "Angebot"
    sheet.append(["Artikel", "Preis", "Anzahl", "Summe"])
    sheet.append(["Tee", 4.9, 3, "=B2*C2"])
    sheet["B2"].number_format = '0.00 "€"'
    sheet.add_table(Table(displayName="Preise", ref="A1:D2"))
    sheet.merge_cells("B4:C4")
    sheet["A6"] = date(2026, 12, 16)
    sheet["D6"] = "=1+1"
    book.create_sheet("Daten").sheet_state = "hidden"
    raw = BytesIO()
    book.save(raw)
    stream = BytesIO()
    with ZipFile(raw) as before, ZipFile(stream, "w") as after:
        for path in before.namelist():
            data = before.read(path)
            if path == "xl/worksheets/sheet1.xml":
                data = data.replace(b"<f>B2*C2</f><v></v>", b"<f>B2*C2</f><v>14.7</v>")
                data = data.replace(b't="inlineStr"><is><t>Tee</t></is>', b't="s"><v>0</v>')
            after.writestr(path, data)
        after.writestr("xl/sharedStrings.xml", b"<sst><si><r><t>T</t></r><r><t>ee</t></r></si></sst>")
    return stream


class ReadTests(unittest.TestCase):
    def test_overview(self):
        src = sample()
        info = inspect_excel(src)
        self.assertEqual(info["source_version"], sha256(src.getvalue()).hexdigest())
        first, second = info["sheets"]
        self.assertEqual(first["used_range"], "A1:D6")
        self.assertEqual(first["tables"], [{"name": "Preise", "range": "A1:D2"}])
        self.assertEqual(first["merged_ranges"], ["B4:C4"])
        self.assertEqual(second["visibility"], "hidden")
        self.assertIsNone(second["used_range"])

    def test_raw_and_cached(self):
        data = inspect_excel(sample(), "Angebot", "A2:D6")
        item, price, count, formula = data["cells"][:4]
        self.assertEqual(item["value"], "Tee")
        self.assertEqual(price["number_format"], '0.00 "€"')
        self.assertEqual(formula["formula"], "=B2*C2")
        self.assertEqual(formula["cached_value"], 14.7)
        self.assertEqual(formula["cache_status"], "possibly_stale")
        self.assertEqual(data["cells"][-1]["cache_status"], "missing")
        self.assertEqual(data["cells"][-4]["type"], "date_serial")
        self.assertEqual(data["cells"][4]["type"], "blank")
        self.assertTrue(data["warnings"])

    def test_limits(self):
        for sheet, area in [("A", None), (None, "A1"), ("X", "A1"), ("Angebot", "A1:A1001"),
                            ("Angebot", "XFE1"), ("Angebot", "C3:B2"), ("Angebot", "A:A")]:
            with self.subTest(area=area), self.assertRaises(ExcelError):
                inspect_excel(sample(), sheet, area)
        with patch("utils.excel_read.MAX_CELLS", 1), self.assertRaises(ExcelError):
            inspect_excel(sample())

    def test_continue(self):
        src = sample()
        with patch("utils.excel_read.PAGE_BYTES", 130):
            page = inspect_excel(src, "Angebot", "A1:B1")
            self.assertTrue(page["truncated"])
            more = inspect_excel(src, "Angebot", "A1:B1", page["next_offset"])
            self.assertEqual(more["cells"][0]["address"], "B1")
            self.assertFalse(more["truncated"])
