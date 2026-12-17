from hashlib import sha256
from io import BytesIO
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image
from fastmcp import Client
from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches
from pydantic import ValidationError

import server
from tools import powerpoint_tool as tool
from tools.powerpoint_edit import EditPresentation, inspect_slides, prepare_edit
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_models import Slide


REQUEST = {"headers": "Bearer demo"}


def photo(color="green"):
    source = BytesIO()
    Image.new("RGB", (240, 120), color).save(source, "PNG")
    source.seek(0)
    return source


def source_file():
    slides = [Slide(title="Plan"), Slide(title="Daten", notes="Mai", chart={
              "categories": ["A", "B"], "series": [{"name": "Stand", "values": [1, 2]}]}),
              Slide(title="Orte", table={"headers": ["Ort"], "rows": [["Bonn"]]}),
              Slide(title="Bild", image={"id": "test"})]
    with patch.object(tool, "download_file", return_value=photo()), \
            patch.object(tool, "publish_office", side_effect=lambda data, *args: data):
        return tool.generate_powerpoint(slides, "Test", REQUEST, "", False, "")


def plan(source, changes):
    return EditPresentation(file_id="abc", file_name="Kopie", changes=changes,
                            expected_version=sha256(source.getbuffer()).hexdigest())


def apply(source, changes):
    body = plan(source, changes)
    output, preview = prepare_edit(source, body, REQUEST, "")
    assert output is None
    body.preview_only = False
    body.preview_id = preview["preview_id"]
    output, report = prepare_edit(source, body, REQUEST, "")
    assert report["comparison"] == preview["comparison"]
    return output


class PowerPointChanges(unittest.TestCase):
    def setUp(self):
        self.source = source_file()
        self.deck = Presentation(self.source)

    def test_slide_order_and_layout(self):
        output = apply(self.source, [
            {"op": "move", "slide": 1, "position": 4},
            {"op": "delete", "slide": 2},
            {"op": "add", "position": 1, "content": {"title": "Start", "bullets": ["A"],
                                                       "layout_name": "Title and Content"}},
            {"op": "duplicate", "slide": 3, "position": 2},
            {"op": "text", "slide": 2, "shape_id": 2, "run": 1, "expected": "Bild", "replacement": "Kopie"}])
        deck = Presentation(output)
        self.assertEqual([s.shapes.title.text for s in deck.slides], ["Start", "Kopie", "Daten", "Bild", "Plan"])
        self.assertEqual(deck.slides[0].slide_layout.name, "Title and Content")
        self.assertEqual(deck.slides[2].notes_slide.notes_text_frame.text, "Mai")
        self.assertEqual(len(set(s.slide_id for s in deck.slides)), 5)
        self.assertEqual(len(self.deck.slides), 4)

    def test_duplicate_chart_notes_and_table(self):
        slides = inspect_slides(self.source, 1, 4)["slides"]
        chart = slides[1]["objects"][-1]
        self.assertEqual(chart["chart"]["series"][0]["values"], [1, 2])
        table = slides[2]["objects"][-1]
        self.assertEqual(table["table"]["cells"][1][0], "Bonn")
        data = {"kind": "column", "categories": ["A", "B"], "series": [{"name": "Stand", "values": [5, 6]}]}
        output = apply(self.source, [
            {"op": "duplicate", "slide": 2},
            {"op": "notes", "slide": 3, "text": "Juni"},
            {"op": "chart", "slide": 3, "shape_id": chart["shape_id"], "data": data},
            {"op": "cell", "slide": 4, "shape_id": table["shape_id"], "row": 1, "column": 1, "text": "Stadt"}])
        deck = Presentation(output)
        for i, value, note in [(1, 1, "Mai"), (2, 5, "Juni")]:
            slide = deck.slides[i]
            self.assertEqual(slide.notes_slide.notes_text_frame.text, note)
            native = slide.shapes[-1].chart
            self.assertEqual(native.series[0].values[0], value)
            workbook = load_workbook(BytesIO(native.part.chart_workbook.xlsx_part.blob))
            self.assertEqual(workbook.active["B2"].value, value)
        cell = deck.slides[3].shapes[-1].table.cell(0, 0)
        self.assertEqual(cell.text, "Stadt")
        self.assertTrue(cell.text_frame.paragraphs[0].font.bold)
        with ZipFile(output) as package:
            self.assertEqual(len([n for n in package.namelist() if n.endswith(".xlsx")]), 2)

    def test_insert_keeps_genfiles_style(self):
        output = apply(self.source, [{"op": "add", "content": {"title": "Ende", "bullets": ["A"]}}])
        slide = Presentation(output).slides[-1]
        self.assertEqual(slide.shapes.title.left, Inches(.6))
        self.assertEqual(slide.shapes.title.text_frame.paragraphs[0].font.name, "Calibri")
        self.assertEqual(str(slide.shapes[-1].fill.fore_color.rgb), "49D5BD")

    def test_picture_swap_and_changed_image(self):
        picture = self.deck.slides[3].shapes[-1]
        changes = [{"op": "duplicate", "slide": 4},
                   {"op": "picture", "slide": 5, "shape_id": picture.shape_id,
                    "image": {"id": "other", "fit": "cover", "alt_text": "Rot"}}]
        with patch.object(tool, "download_file", side_effect=lambda *_: photo("red")):
            output = apply(self.source, changes)
        deck = Presentation(output)
        original, copy = deck.slides[3].shapes[-1], deck.slides[4].shapes[-1]
        self.assertEqual(original.image.blob, picture.image.blob)
        self.assertNotEqual(original.image.blob, copy.image.blob)
        self.assertEqual((copy.shape_id, copy.left, copy.width), (picture.shape_id, picture.left, picture.width))
        body = plan(self.source, changes)
        with patch.object(tool, "download_file", side_effect=[photo("red"), photo("blue")]):
            _, preview = prepare_edit(self.source, body, REQUEST, "")
            body.preview_only = False
            body.preview_id = preview["preview_id"]
            with self.assertRaisesRegex(ValueError, "Preview mismatch"):
                prepare_edit(self.source, body, REQUEST, "")

    def test_stale_account_plan_and_source(self):
        body = plan(self.source, [{"op": "delete", "slide": 2}])
        _, preview = prepare_edit(self.source, body, REQUEST, "")
        body.preview_id = preview["preview_id"]
        body.preview_only = False
        with self.assertRaisesRegex(ValueError, "Preview mismatch"):
            prepare_edit(self.source, body, {"headers": "Bearer other"}, "")
        body.changes[0].slide = 3
        with self.assertRaisesRegex(ValueError, "Preview mismatch"):
            prepare_edit(self.source, body, REQUEST, "")
        with self.assertRaisesRegex(ValueError, "Source changed"):
            prepare_edit(BytesIO(b"changed"), body, REQUEST, "")
        with self.assertRaises(ValidationError):
            EditPresentation(file_id="abc", file_name="Test", changes=[{"op": "delete", "slide": 1}])

    def test_invalid_operation(self):
        for changes in ([{"op": "delete", "slide": 1}] * 4, [{"op": "move", "slide": 3, "position": 9}],
                        [{"op": "cell", "slide": 1, "shape_id": 2, "row": 1, "column": 1, "text": "Test"}]):
            with self.assertRaises(ValueError):
                apply(self.source, changes)
        link = self.deck.slides[0].shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(1), Inches(1))
        link.click_action.target_slide = self.deck.slides[1]
        linked = BytesIO()
        self.deck.save(linked)
        with self.assertRaisesRegex(ValueError, "links to"):
            apply(linked, [{"op": "delete", "slide": 2}])

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
    def test_pdf(self):
        output = apply(self.source, [{"op": "duplicate", "slide": 2}, {"op": "move", "slide": 3, "position": 1},
                                     {"op": "add", "content": {"title": "Ende", "notes": "Intern"}}])
        report, preview = inspect_pdf(convert_to_pdf(output, "pptx"), output, "pptx")
        self.assertEqual(report["page_count"], 6)
        self.assertEqual(report["text"]["missing_tokens"], 0)
        self.assertTrue(preview.getvalue().startswith(b"\x89PNG"))


class EditProtocol(unittest.IsolatedAsyncioTestCase):
    async def test_preview_and_apply(self):
        source = source_file()
        self.enterContext(patch("server.get_http_headers", return_value={"authorization": "Bearer test"}))
        self.enterContext(patch("utils.request_guard.get_user_id", return_value="alice"))
        self.enterContext(patch("tools.powerpoint_edit.download_file", return_value=source))
        upload = self.enterContext(patch("tools.powerpoint_edit.publish_office", return_value='{"file_path_download":"ok"}'))
        async with Client(server.mcp) as client:
            info = (await client.call_tool("analyze_powerpoint", {"file_id": "abc"})).data
            body = {"file_id": "abc", "file_name": "Test", "expected_version": info["source_version"],
                    "changes": [{"op": "duplicate", "slide": 1}]}
            preview = (await client.call_tool("edit_powerpoint", {"body": body})).data
            self.assertTrue(preview["preview_only"])
            upload.assert_not_called()
            body.update(preview_only=False, preview_id=preview["preview_id"])
            result = (await client.call_tool("edit_powerpoint", {"body": body})).data
            self.assertEqual(result["comparison"]["after"], 5)
            upload.assert_called_once()
