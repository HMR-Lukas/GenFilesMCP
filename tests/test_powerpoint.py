import json
import unittest
from io import BytesIO
from zipfile import ZipFile
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pydantic import ValidationError

from tools import powerpoint_tool as tool
from tools.powerpoint_edit import inspect_slides, edit_slides, TextEdit
from utils.pydantic_models_endpoints import GeneratePowerPointRequest
from utils.quality_comparison import compare_content


def image(fmt="PNG"):
    data = BytesIO()
    Image.new("RGB", (240, 480), "navy").save(data, fmt)
    data.seek(0)
    return data


class PowerPointTests(unittest.TestCase):
    def setUp(self):
        self.publish = self.enterContext(patch.object(tool, "publish_office", side_effect=lambda data, *args: data))

    def render(self, *slides):
        body = GeneratePowerPointRequest(file_name="Test", slides=slides)
        return tool.generate_powerpoint(body.slides, "Test", {"headers": "Bearer test"}, "local", False, "")

    def test_upload_and_reuse(self):
        spec = {"id": "abc", "caption": "Bild", "alt_text": "Portrait"}
        with patch.object(tool, "download_file", return_value=image("WEBP")) as download:
            deck = Presentation(self.render({"title": "A", "image": spec},
                                            {"title": "B", "image": spec, "bullets": ["Text"]}))
        download.assert_called_once_with("local", "Bearer test", "abc")
        for slide in deck.slides:
            pic, = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertEqual(pic.image.ext, "png")
            self.assertAlmostEqual(pic.width / pic.height, 0.5)
            self.assertEqual(pic._element.nvPicPr.cNvPr.get("descr"), "Portrait")
            self.assertEqual(slide.shapes[-1].text, "Bild")
            self.assertLessEqual(pic.left + pic.width, deck.slide_width)
        text = slide.placeholders[1]
        self.assertLessEqual(text.left + text.width, pic.left)

    def test_layout_and_notes(self):
        deck = Presentation(self.render({"title": "Plan", "subtitle": "April", "notes": "Intern"},
                                        {"title": "Ziele", "bullets": ["A", "B"]}))
        self.assertEqual(deck.slides[0].placeholders[1].text, "April")
        self.assertEqual(deck.slides[0].notes_slide.notes_text_frame.text, "Intern")
        self.assertEqual(deck.slides[1].placeholders[1].text, "A\nB")
        self.assertFalse(deck.slides[1].has_notes_slide)
        with self.assertRaises(ValidationError):
            self.render({"title": "A", "subtitle": "B", "bullets": ["C"]})

    def test_native_data(self):
        table = {"headers": ["Ort", "Wert"], "rows": [["Köln", 12]]}
        chart = {"categories": ["A", "B"], "series": [{"name": "Wert", "values": [2, 4]}]}
        deck = Presentation(self.render({"title": "T", "table": table},
                                        *[{"title": k, "chart": dict(chart, kind=k)}
                                          for k in ("bar", "column", "line")]))
        self.assertEqual(deck.slides[0].shapes[-1].table.cell(1, 1).text, "12")
        for i in range(1, 4):
            native = deck.slides[i].shapes[-1].chart
            self.assertEqual(native.series[0].values, (2, 4))
            self.assertTrue(native.part.chart_workbook.xlsx_part.blob.startswith(b"PK"))
        for invalid in (dict(table=table, chart=chart), dict(table=dict(table, rows=[[1]])),
                        dict(chart=dict(chart, categories=["A"]))):
            with self.assertRaises(ValidationError):
                self.render({"title": "T", **invalid})

    def test_copy_and_conflict(self):
        source = self.render({"title": "Plan"}, {"title": "Mai", "notes": "Intern"})
        page, = inspect_slides(source, 2, 1)["slides"]
        self.assertEqual(page["notes"], "Intern")
        title = page["objects"][0]
        change = TextEdit(slide=2, shape_id=title["shape_id"], run=1,
                          expected=title["runs"][0]["text"], replacement="Juni")
        output = edit_slides(source, [change])
        self.assertEqual(Presentation(output).slides[1].shapes.title.text, "Juni")
        with ZipFile(source) as before, ZipFile(output) as after:
            self.assertEqual([n for n in before.namelist() if before.read(n) != after.read(n)],
                             ["ppt/slides/slide2.xml"])
        with self.assertRaises(ValueError):
            edit_slides(output, [change])
        reordered = Presentation(source)
        ids = reordered.slides._sldIdLst
        ids.insert(0, ids[1])
        other = BytesIO()
        reordered.save(other)
        change.slide = 1
        result = Presentation(edit_slides(other, [change]))
        self.assertEqual([s.shapes.title.text for s in result.slides], ["Juni", "Plan"])

    def test_geometry(self):
        source = self.render({"title": "Plan", "bullets": ["Text"]})
        report = compare_content([[("Plan", 0, 0), ("Text", 0, 0)]], ["Calibri"], source, "pptx")
        self.assertEqual(report["warnings"], [])
        deck = Presentation(source)
        shape = deck.slides[0].placeholders[1]
        shape.top = 0
        shape.left = -100
        shape.text = "Text " * 500
        output = BytesIO()
        deck.save(output)
        report = compare_content([[]], [], output, "pptx")
        codes = {w["code"] for w in report["warnings"] if w.get("slide") == 1}
        self.assertEqual(codes, {"possible_text_overflow", "shape_outside_slide", "possible_shape_overlap"})

    def test_public_image(self):
        url = "https://example.org/a.jpg"
        with patch.object(tool, "download_web_image", return_value=image("JPEG")) as download:
            slide = Presentation(self.render({"title": "A", "image": {"url": url}})).slides[0]
        download.assert_called_once_with(url)
        self.assertEqual(slide.shapes[-1].image.ext, "jpg")

    def test_invalid_images(self):
        for source in ({}, {"id": "../a"}, {"url": "http://example.org"}, {"id": "a", "url": "https://x"}):
            with self.assertRaises(ValidationError):
                self.render({"title": "A", "image": source})
        with patch.object(tool, "download_file", return_value=BytesIO(b"bad")):
            result = self.render({"title": "A"}, {"title": "B", "image": {"id": "abc"}})
            self.assertIn("Slide 2", json.loads(result)["error"])
        self.publish.assert_not_called()


class PowerPointProtocolTests(unittest.IsolatedAsyncioTestCase):
    async def test_generate_read_edit(self):
        from fastmcp import Client
        import server

        self.enterContext(patch("server.get_http_headers", return_value={"authorization": "Bearer test"}))
        self.enterContext(patch("utils.request_guard.get_user_id", return_value="alice"))
        self.enterContext(patch("utils.office_export.get_user_id", return_value="alice"))
        self.enterContext(patch("utils.office_export.create_knowledge"))
        upload = self.enterContext(patch("utils.office_export.upload_file",
                                         return_value=('{"file_path_download":"ok"}', {})))
        self.enterContext(patch.object(tool, "download_file", return_value=image()))
        async with Client(server.mcp) as client:
            await client.call_tool("generate_powerpoint", {"body": {
                "file_name": "Demo", "slides": [{"title": "Mai", "image": {"id": "photo"}}]}})
            data = upload.call_args.kwargs["file_data"]
            self.enterContext(patch("tools.powerpoint_edit.download_file", return_value=data))
            report = (await client.call_tool("analyze_powerpoint", {"file_id": "demo"})).data
            title = report["slides"][0]["objects"][0]
            await client.call_tool("edit_powerpoint", {"body": {
                "file_id": "demo", "file_name": "Update", "edits": [
                    {"slide": 1, "shape_id": title["shape_id"], "run": 1,
                     "expected": "Mai", "replacement": "Juni"}]}})
            self.assertEqual(upload.call_count, 2)
            result = Presentation(upload.call_args.kwargs["file_data"])
            self.assertEqual(result.slides[0].shapes.title.text, "Juni")
            self.assertEqual(result.slides[0].shapes[-1].image.ext, "png")
