from io import BytesIO
import json
import shutil
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Cm
from PIL import Image

from utils.office_export import convert_to_pdf, inspect_uploaded, publish_office
from utils.pdf_inspection import inspect_pdf
from utils.quality_comparison import compare_content
from utils.upload_file import upload_file


def prices(rows, font="Carlito", repeat=True):
    document = Document()
    document.styles["Normal"].font.name = font
    table = document.add_table(rows=1, cols=2)
    if repeat:
        table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    table.cell(0, 0).text = "Item"
    table.cell(0, 1).text = "Price"
    for item, price in rows:
        row = table.add_row()
        row.height = Cm(13)
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        row.cells[0].text = item
        row.cells[1].text = price
    output = BytesIO()
    document.save(output)
    output.seek(0)
    return output


HEADER = [("Item", 20, 10), ("Price", 150, 10)]
ROWS = [("Tea", "3,90"), ("Coffee", "4,20")]


class ComparisonTests(unittest.TestCase):
    def compare(self, pages, rows=ROWS):
        return compare_content(pages, ["Carlito-Bold"], prices(rows), "docx")

    def test_swapped_prices(self):
        report = self.compare([HEADER + [("Tea", 20, 25), ("4,20", 150, 25),
                                         ("Coffee", 20, 38), ("3,90", 150, 38)]])
        self.assertEqual(report["text"]["missing_tokens"], 0)
        self.assertEqual(report["tables"][0]["flagged"], 2)

    def test_centered_price_beside_multiline_key(self):
        report = self.compare([HEADER + [("Tea", 20, 25), ("Green", 20, 41), ("3,90", 150, 33),
                                         ("Coffee", 20, 70), ("4,20", 150, 70)]],
                              [("Tea\nGreen", "3,90"), ROWS[1]])
        self.assertEqual(report["tables"][0]["matched"], 2)

    def test_header_and_split_row(self):
        report = self.compare([HEADER + [("Tea", 20, 20)], [("3,90", 150, 20),
                               ("Coffee", 20, 55), ("4,20", 150, 55)]])
        self.assertEqual(report["tables"][0]["flagged"], 1)
        self.assertIn("missing_repeated_header", [w["code"] for w in report["warnings"]])

    def test_ambiguous_and_partial_results(self):
        pages = [HEADER + [("Tea", 20, 20), ("Tea", 20, 50)]]
        report = self.compare(pages)
        self.assertIn("ambiguous_table_rows", report["unverified"])
        partial = compare_content(pages, [], prices(ROWS), "docx", complete=False)
        self.assertFalse(partial["warnings"])
        self.assertIn("page_limit_source_comparison_skipped", partial["unverified"])

    @patch("utils.upload_file.get")
    @patch("utils.upload_file.post")
    def test_png_does_not_trigger_ingestion(self, post, get):
        post.return_value.status_code = 200
        post.return_value.json.return_value = {"id": "test"}
        result, _ = upload_file("url", "Bearer demo", BytesIO(), "preview", "png")
        self.assertEqual(json.loads(result)["url"], "/api/v1/files/test/content")
        self.assertEqual(post.call_args.kwargs["params"]["process"], "false")
        get.assert_not_called()


@unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftoppm"), "Docker integration")
class RenderTests(unittest.TestCase):
    def test_one_two_five_pages(self):
        for count in (1, 2, 5):
            with self.subTest(count=count):
                source = prices([(f"Product{i}", f"{i+1},80") for i in range(count)])
                pdf = convert_to_pdf(source, "docx")
                report, preview = inspect_pdf(pdf, source, "docx")
                self.assertEqual(report["page_count"], count)
                self.assertEqual(report["tables"][0]["matched"], count)
                self.assertEqual(report["status"], "no_issues_detected", report)
                self.assertEqual(Image.open(preview).format, "PNG")

    def test_blank_page(self):
        buffer = BytesIO()
        Document().save(buffer)
        report, _ = inspect_pdf(convert_to_pdf(buffer, "docx"))
        self.assertIn("possibly_blank_page", [w["code"] for w in report["warnings"]])

    def test_real_missing_value_font_and_header(self):
        reference = prices(ROWS, font="MissingExampleFont")
        pdf = convert_to_pdf(prices([ROWS[0], ("Coffee", "")], repeat=False), "docx")
        report, preview = inspect_pdf(pdf, reference, "docx", 2)
        self.assertEqual(max(Image.open(preview).size), 1600)
        self.assertEqual(report["status"], "review")
        self.assertEqual(report["preview_pages"], [2])
        self.assertEqual(report["tables"][0]["flagged"], 1)
        codes = [item["code"] for item in report["warnings"]]
        for code in ("possible_font_substitution", "source_text_not_found", "missing_repeated_header"):
            self.assertIn(code, codes)
        with self.assertRaisesRegex(ValueError, "Choose a page"):
            inspect_pdf(pdf, preview_page=3)
        report, _ = inspect_pdf(pdf)
        self.assertIn("no_office_reference", report["unverified"])


class PublishingTests(unittest.TestCase):
    def setUp(self):
        self.args = ({"headers": {"authorization": "Bearer demo"}}, "owui", False, "collection")
        self.enterContext(patch("utils.office_export.get_user_id", return_value="user"))
        self.convert = self.enterContext(patch("utils.office_export.convert_to_pdf", return_value=BytesIO(b"pdf")))
        self.check = self.enterContext(patch("utils.office_export.inspect_pdf",
                                  return_value=({"status": "no_issues_detected", "unverified": []}, BytesIO())))
        self.upload = self.enterContext(patch("utils.office_export.upload_file"))
        self.upload.side_effect = lambda **kw: ({"url": "preview"} if kw["file_type"] == "png"
                                                 else {"file_path_download": kw["file_type"]}, {})

    def test_dual_reuses_pdf(self):
        result = json.loads(publish_office(BytesIO(), "docx", "File", *self.args, "both", True))
        self.assertEqual(result["quality"]["preview"]["url"], "preview")
        self.convert.assert_called_once()
        self.assertIs(self.check.call_args.args[0], self.upload.call_args_list[1].kwargs["file_data"])
        self.assertEqual(set(result), {"quality", "pdf", "docx"})

    def test_inspection_failure_preserves_requested_format(self):
        self.check.side_effect = RuntimeError("unavailable")
        result = json.loads(publish_office(BytesIO(), "docx", "File", *self.args, "original", True))
        self.assertEqual(result["file_path_download"], "docx")
        self.assertEqual(result["quality"]["status"], "unavailable")
        self.upload.assert_called_once()

    @patch("utils.office_export.download_file")
    def test_existing_pair_does_not_regenerate(self, fetch):
        fetch.side_effect = [BytesIO(b"source"), BytesIO(b"pdf")]
        result = inspect_uploaded("src", "File.docx", *self.args[:2], 1, "pdf")
        self.assertIn("preview", result)
        self.convert.assert_not_called()
        self.assertEqual(fetch.call_count, 2)
