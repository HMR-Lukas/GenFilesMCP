import json
import unittest
from io import BytesIO
from unittest.mock import patch

from docx import Document
from pydantic import ValidationError
from requests import Timeout

from tools.docx_tool import full_context_docx, review_docx
from utils.document_builder import build_docx_from_dict
from utils.download_file import download_file
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.pydantic_models_arguments import ReviewComment
from utils.pydantic_models_endpoints import DocxBodyElements
from utils.upload_file import upload_file


TABLE = {"table_headers": ["Product", "Price"], "table_rows": [["Tea", "4.90"]]}


def build(elements, **settings):
    body = DocxBodyElements(file_name="Audit", document_elements=elements, **settings)
    return build_docx_from_dict(
        {"metadata": body.document_cover.model_dump(), "columns_body": body.columns_body,
         "sections": generate_word_template_body_check(body)}, BytesIO(), {}, ""
    )


class WordStabilityTests(unittest.TestCase):
    def test_adjacent_paragraphs_and_emphasis(self):
        doc = Document(build([{"paragraph": {"text": "**Alpha**."}}, {"paragraph": {"text": "*Beta*."}}]))
        self.assertEqual([p.text for p in doc.paragraphs], ["Alpha.", "Beta."])
        self.assertTrue(any(r.bold and r.text == "Alpha" for r in doc.paragraphs[0].runs))
        self.assertTrue(any(r.italic and r.text == "Beta" for r in doc.paragraphs[1].runs))

    def test_blank_and_partial_cover(self):
        elements = [{"paragraph": {"text": "Text"}}]
        for columns in (1, 2):
            doc = Document(build(elements, document_cover={"author": "  ", "page_break": True},
                                 columns_body=columns))
            self.assertEqual([p.text for p in doc.paragraphs], ["Text"])
        doc = Document(build(elements, document_cover={"title": "Title", "year": "2026"}))
        self.assertEqual([p.text for p in doc.paragraphs], ["Title", "2026", "Text"])

    def test_fixed_widths_and_cell_overrides_must_fit(self):
        for columns, widths in [(1, [12, 12]), (2, [4, 3])]:
            for setting in ({"column_widths_cm": widths}, {"cell_widths_cm": [widths, widths]}):
                with self.subTest(setting=setting), self.assertRaisesRegex(ValueError, "available .*column_weights"):
                    build([{"table": {**TABLE, **setting}}], columns_body=columns)
        build([{"table": {**TABLE, "column_widths_cm": [10, 5.24]}}])

    def test_unknown_option_includes_supported_fields(self):
        with self.assertRaisesRegex(ValidationError, "unknown_color.*column_weights"):
            build([{"table": {**TABLE, "unknown_color": "990000"}}])


class WordReviewTests(unittest.TestCase):
    def setUp(self):
        self.stream = build([{"paragraph": {"text": "Intro"}}, {"paragraph": {"text": ""}},
                             {"table": {**TABLE, "cell_widths_cm": [[8, 4], [7, 5]]}},
                             {"paragraph": {"text": "End"}}])
        self.enterContext(patch("tools.docx_tool.download_file", return_value=self.stream))
        self.enterContext(patch("tools.docx_tool.get_user_id", return_value="user"))
        self.upload = self.enterContext(patch("tools.docx_tool.upload_file",
                                             return_value=('{"file_path_download":"link"}', {})))

    def review(self, *comments):
        return json.loads(review_docx("id", "Test.docx", [ReviewComment(**item) for item in comments],
                                      {}, "", False, "Reviewer", ""))

    def test_roundtrip_cell_and_paragraph(self):
        blocks = json.loads(full_context_docx("id", "Test.docx", {}, ""))["body"]
        self.assertEqual([b["type"] for b in blocks], ["paragraph", "table", "paragraph"])
        self.assertEqual([blocks[0]["index"], blocks[2]["index"]], [0, 2])
        row = blocks[1]["rows"][1]
        self.assertEqual([c["text"] for c in row], ["Tea", "4.90"])
        result = self.review({"cell": row[1]["cell"], "comment": "Price?"},
                             {"index": 2, "comment": "End?"}, {"index": 999, "comment": "Missing"})
        self.assertEqual(result["file_path_download"], "link")
        self.assertEqual(result["review"]["applied"], 2)
        self.assertEqual(result["review"]["rejected"][0]["position"], 2)
        doc = Document(self.upload.call_args.kwargs["file_data"])
        self.assertEqual([comment.text for comment in doc.comments], ["Price?", "End?"])
        self.assertTrue(doc.tables[0].rows[1].cells[-1]._tc.xpath(".//w:commentRangeStart"))
        self.assertTrue(doc.paragraphs[2]._p.xpath(".//w:commentRangeStart"))

    def test_no_upload_without_valid_comment(self):
        address = {"table": 0, "row": 1, "column": 1}
        result = self.review({"index": 999, "comment": "Missing"}, {"index": 1, "comment": "Empty"},
                             {"index": 0, "comment": " "}, {"index": 0, "cell": address, "comment": "Both"},
                             {"cell": {**address, "row": -1}, "comment": "Invalid"},
                             {"cell": {**address, "column": 2}, "comment": "Missing"})
        self.assertIn("error", result)
        self.assertEqual(len(result["review"]["rejected"]), 6)
        self.upload.assert_not_called()


class TransferTests(unittest.TestCase):
    @patch("utils.download_file.get", side_effect=Timeout())
    def test_download_timeout(self, get):
        result = download_file("url", "token", "id")
        self.assertIn("timed out", result["error"]["message"])
        self.assertIn("timeout", get.call_args.kwargs)

    @patch("utils.upload_file.post")
    @patch("utils.upload_file.get", side_effect=Timeout())
    def test_status_timeout(self, get, post):
        post.return_value.status_code = 200
        post.return_value.json.return_value = {"id": "test"}
        with self.assertRaisesRegex(TimeoutError, "processing status timed out"):
            upload_file("url", "token", BytesIO(), "test", "docx")
        self.assertIn("timeout", get.call_args.kwargs)
