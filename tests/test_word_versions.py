from io import BytesIO
import json
import shutil
import unittest
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from pydantic import ValidationError

from tools.docx_tool import compare_docx, edit_docx
from utils.pydantic_models_endpoints import EditDocxRequest, TableEdit
from utils.word_edit import edit_document
from utils.word_versions import compare_versions, version


def save(doc):
    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def sample():
    doc = Document()
    doc.add_heading("Menu", 1)
    doc.add_paragraph("Today")
    table = doc.add_table(rows=3, cols=2, style="Table Grid")
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for row, values in zip(table.rows, [("Drink", "Price"), ("Tea", "3,90"), ("Coffee", "4,20")]):
        for cell, value in zip(row.cells, values):
            cell.text = value
    return save(doc)


def request(**kwargs):
    return EditDocxRequest(file_id="file", file_name="Menu.docx", **kwargs)


PRICE = {"cell": {"table": 0, "row": 1, "column": 1}, "find": "3,90", "text": "4,50"}


class VersionTests(unittest.TestCase):
    def setUp(self):
        self.src = sample()
        self.download = self.enterContext(patch("tools.docx_tool.download_file", return_value=self.src))
        self.publish = self.enterContext(patch("tools.docx_tool.publish_office", return_value='{"file_path_download":"link"}'))

    def edit(self, **args):
        return edit_docx(request(**args), {}, "owui", False, "")

    def test_preview_apply_and_compare(self):
        v = version(self.src)
        preview = self.edit(edits=[PRICE], preview_only=True, expected_version=v)
        self.publish.assert_not_called()
        report = preview["comparison"]
        self.assertTrue(report["verified"])
        self.assertEqual(report["unchanged_cells_checked"], 5)
        self.assertEqual(report["change_count"], 1)
        self.assertEqual(report["changes"][0]["before"], "3,90")
        self.assertEqual(report["changes"][0]["after"], "4,50")
        response = json.loads(self.edit(edits=[PRICE], preview_id=preview["preview_id"]))
        self.assertEqual(response["file_path_download"], "link")
        result = self.publish.call_args.args[0]
        self.assertEqual(version(self.src), v)
        self.download.side_effect = [self.src, result]
        diff = compare_docx("before", "after", {}, "")
        self.assertEqual(diff["changes"], report["changes"])
        self.assertEqual(diff["result_version"], version(result))
        self.assertEqual(diff["changed_parts"], [])

    def test_stale_preview_and_input_version(self):
        v = version(self.src)
        preview = self.edit(edits=[PRICE], preview_only=True)
        other = dict(PRICE, text="100")
        self.assertIn("error", self.edit(edits=[other], preview_id=preview["preview_id"]))
        doc = Document(self.src)
        doc.add_paragraph("new revision")
        self.download.return_value = save(doc)
        for args in ({"expected_version": v}, {"preview_id": preview["preview_id"]}):
            self.assertIn("error", self.edit(edits=[PRICE], **args))
        self.publish.assert_not_called()

    def test_unrelated_change_blocks_upload(self):
        doc = Document(self.src)
        doc.tables[0].cell(1, 1).text = "4,50"
        doc.tables[0].cell(2, 1).text = "999"
        with patch("tools.docx_tool.edit_document", return_value=save(doc)):
            result = self.edit(edits=[PRICE])
        self.assertIn("untargeted cell", result["error"]["message"])
        self.publish.assert_not_called()

    def test_multiple_paragraph_edits(self):
        result = self.edit(preview_only=True, edits=[
            {"index": 0, "action": "insert_after", "text": "Intro"},
            {"index": 1, "text": "Tomorrow"},
            {"action": "append", "text": "End"},
            {"action": "format", "cell": PRICE["cell"], "fill": "#AABBCC"},
        ])
        self.assertTrue(result["comparison"]["verified"])
        self.assertIn("format_or_markup", [c["change"] for c in result["comparison"]["changes"]])

    def test_failed_repair_blocks_upload(self):
        with patch("tools.docx_tool.convert_to_pdf"), patch("tools.docx_tool.inspect_pdf",
                return_value=({"tables": [], "warnings": []}, None)):
            result = self.edit(table_edit={"table": 0, "action": "repair_page_breaks"})
        self.assertFalse(result["error"]["uploaded"])
        self.publish.assert_not_called()

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftoppm"), "Docker integration")
    def test_verified_repair_reuses_checked_pdf(self):
        response = self.edit(table_edit={"table": 0, "action": "repair_page_breaks"})
        self.assertNotIn("error", response)
        pdf, quality, _ = self.publish.call_args.kwargs["checked"]
        self.assertTrue(pdf.getvalue().startswith(b"%PDF-"))
        self.assertEqual(quality["tables"][0]["matched"], 2)
        table = Document(self.publish.call_args.args[0]).tables[0]
        self.assertEqual(len(table._tbl.xpath("./w:tr/w:trPr/w:cantSplit")), 3)


class TableEditTests(unittest.TestCase):
    def apply(self, src, action, **opts):
        op = TableEdit(table=0, action=action, **opts)
        result = edit_document(src, [], op)
        diff = compare_versions(src, result, edits=[], table_edit=op)
        self.assertTrue(diff["verified"])
        return result

    def test_add_and_remove(self):
        src = sample()
        rows = self.apply(src, "insert_row", row=2, values=["Milk", "1,80"])
        self.assertEqual(Document(rows).tables[0].cell(2, 0).text, "Milk")
        cols = self.apply(rows, "insert_column", column=1, values=["Size", "S", "M", "L"])
        table = Document(cols).tables[0]
        self.assertEqual(table.cell(2, 1).text, "M")
        self.assertEqual(sum(c.width for c in table.columns), sum(c.width for c in Document(src).tables[0].columns))
        reverted = self.apply(self.apply(cols, "delete_row", row=2), "delete_column", column=1)
        self.assertEqual([c.text for r in Document(reverted).tables[0].rows for c in r.cells],
                         ["Drink", "Price", "Tea", "3,90", "Coffee", "4,20"])

    def test_vertical_merge_split(self):
        merged = self.apply(sample(), "merge_cells", row=1, column=0, end_row=2)
        self.assertEqual(Document(merged).tables[0].cell(1, 0).text, "Tea\nCoffee")
        split = self.apply(merged, "split_cell", row=1, column=0)
        self.assertEqual(Document(split).tables[0].cell(2, 0).text, "")
        self.assertEqual(Document(split).tables[0].cell(1, 0).text, "Tea\nCoffee")

    def test_horizontal_merge_split(self):
        merged = self.apply(sample(), "merge_cells", row=1, column=0, end_column=1)
        self.assertEqual(Document(merged).tables[0].cell(1, 0).text, "Tea\n3,90")
        with self.assertRaises(ValueError):
            self.apply(merged, "delete_column", column=1)
        split = self.apply(merged, "split_cell", row=1, column=0)
        self.assertEqual([cell.text for cell in Document(split).tables[0].rows[1].cells], ["Tea\n3,90", ""])

    def test_invalid_operation(self):
        with self.assertRaises(ValidationError):
            request(edits=[PRICE], table_edit={"action": "delete_row", "table": 0, "row": 1})
        for action, args in [("insert_row", {"row": 1, "values": ["X"]}),
                             ("delete_column", {"column": 5}), ("split_cell", {"row": 1, "column": 1})]:
            with self.assertRaises(ValueError):
                self.apply(sample(), action, **args)
