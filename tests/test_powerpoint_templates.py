from io import BytesIO
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from pptx import Presentation
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.util import Inches
from PIL import Image
from urllib3 import HTTPResponse

from tools import powerpoint_tool as tool
from utils import design_library as library
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.powerpoint_template import open_template
from utils.web_image import download_web_template


def template(potx=False):
    deck = Presentation()
    deck.slide_layouts[1].name = "Bericht"
    deck.core_properties.author = "Private Author"
    sample = deck.slides.add_slide(deck.slide_layouts[0])
    sample.shapes.title.text = "Private Sample"
    sample.notes_slide.notes_text_frame.text = "Private Notes"
    data = BytesIO()
    deck.save(data)
    if not potx:
        return data.getvalue()
    converted = BytesIO()
    with ZipFile(data) as source, ZipFile(converted, "w") as out:
        for name in source.namelist():
            blob = source.read(name)
            if name == "[Content_Types].xml":
                blob = blob.replace(CT.PML_PRESENTATION_MAIN.encode(), CT.PML_TEMPLATE_MAIN.encode())
            out.writestr(name, blob)
    return converted.getvalue()


class TemplateTests(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(patch.object(library, "PERSONAL", root / "personal"))
        self.enterContext(patch.object(library, "SHARED", root / "shared"))
        self.enterContext(patch.object(library, "_fonts", return_value={}))
        self.enterContext(patch.object(library, "get_user_id", return_value="one"))
        self.request = {"headers": {"authorization": "Bearer test"}}
        self.enterContext(patch.object(tool, "publish_office", side_effect=lambda data, *args: data))

    def render(self, layout):
        slides = [Slide(title="Plan", subtitle="Köln"), Slide(title="Ziele", bullets=["A", "B"],
                  layout_name="Bericht"), Slide(title="Daten", table={"headers": ["Wert"], "rows": [[3]]}),
                  Slide(title="Verlauf", chart={"categories": ["A", "B"],
                        "series": [{"name": "Wert", "values": [1, 2]}]})]
        return tool.generate_powerpoint(slides, "Test", self.request, "webui", False, "", layout=layout)

    def test_potx_library_and_scope(self):
        with patch.object(library, "_fetch", return_value=template(True)):
            library.save_asset(self.request, "webui", "abc", "Brand.potx")
        self.assertEqual(library.list_assets("one")["powerpoint_templates"], ["Brand.potx"])
        self.assertNotIn("Brand.potx", library.list_assets("one")["templates"])
        self.assertEqual(library.list_assets("two")["powerpoint_templates"], [])
        output = self.render(PowerPointLayout(template_name="Brand.potx"))
        with ZipFile(output) as package:
            self.assertNotIn(CT.PML_TEMPLATE_MAIN.encode(), package.read("[Content_Types].xml"))
            self.assertFalse(any(b"Private" in package.read(n) for n in package.namelist()))
        deck = Presentation(output)
        self.assertEqual(deck.slide_width, Inches(10))
        self.assertEqual(len(deck.slides), 4)
        self.assertEqual(deck.slides[1].slide_layout.name, "Bericht")
        self.assertEqual(deck.slides[1].placeholders[1].text, "A\nB")
        self.assertIsNone(deck.slides[1].shapes.title.text_frame.paragraphs[0].font.name)
        for slide in deck.slides:
            for shape in slide.shapes:
                self.assertLessEqual(shape.left + shape.width, deck.slide_width)

    def test_direct_and_persistent_download(self):
        url = "https://example.org/deck.pptx"
        with patch.object(library, "download_web_template", side_effect=lambda *_: BytesIO(template())) as get:
            self.render(PowerPointLayout(template_url=url))
            self.assertFalse(library.list_assets("one")["powerpoint_templates"])
            library.save_asset(self.request, "webui", file_name="Test.pptx", template_url=url)
            self.render(PowerPointLayout(template_name="Test.pptx"))
            self.assertEqual(get.call_count, 2)

    def test_private_redirect_and_credentials(self):
        dns = [[(2, 1, 6, "", (ip, 443))] for ip in ("93.184.216.34", "127.0.0.1")]
        with patch("utils.web_image.socket.getaddrinfo", side_effect=dns), \
                patch("utils.web_image.urllib3.HTTPSConnectionPool") as pool:
            request = pool.return_value.__enter__.return_value.urlopen
            request.return_value = HTTPResponse(status=302, headers={"Location": "https://localhost/a"},
                                                body=BytesIO(), preload_content=False)
            with self.assertRaisesRegex(ValueError, "public Internet"):
                download_web_template("https://example.org/file", library.LIMIT)
            self.assertNotIn("Authorization", request.call_args.kwargs["headers"])
            self.assertEqual(pool.call_count, 1)

    def test_invalid_template(self):
        with self.assertRaises(ValueError):
            open_template(b"<html>Login</html>")
        with self.assertRaises(ValueError):
            PowerPointLayout(template_name="A.potx", template_file_id="abc")
        with self.assertRaises(ValueError):
            self.render(PowerPointLayout(template_name="missing.pptx"))
        with self.assertRaises(ValueError):
            PowerPointLayout(template_url="file:///tmp/test.pptx")

    def test_external_media_blocked(self):
        data = BytesIO()
        with ZipFile(BytesIO(template())) as source, ZipFile(data, "w") as out:
            for name in source.namelist():
                blob = source.read(name)
                if name == "ppt/slideMasters/_rels/slideMaster1.xml.rels":
                    blob = blob.replace(b"</Relationships>", b'<Relationship Type="image" Id="rId900" '
                                        b'TargetMode="External" Target="https://example.org/a.png"/></Relationships>')
                out.writestr(name, blob)
        with self.assertRaisesRegex(ValueError, "linked media"):
            open_template(data.getvalue())

    def test_logo_and_picture_placeholder(self):
        logo = BytesIO()
        Image.new("RGB", (90, 50), "green").save(logo, "PNG")
        logo.seek(0)
        style = PowerPointLayout(template_file_id="abc", logo={"id": "photo"},
                                 font_name="Arial", accent_color="0033aa")
        slides = [Slide(title="Bild", layout_name="Picture with Caption", image={"id": "photo"}),
                  Slide(title="Ende")]
        with patch.object(library, "_fetch", return_value=template()), \
                patch.object(tool, "download_file", return_value=logo) as get:
            deck = Presentation(tool.generate_powerpoint(slides, "Test", self.request, "webui",
                                                        False, "", layout=style))
        get.assert_called_once()
        slide = deck.slides[0]
        self.assertEqual(slide.slide_layout.name, "Picture with Caption")
        font = slide.shapes.title.text_frame.paragraphs[0].font
        self.assertEqual(font.name, "Arial")
        self.assertEqual(str(font.color.rgb), "0033AA")
        self.assertEqual(slide.shapes[-1].image.blob, deck.slides[1].shapes[-1].image.blob)
        self.assertGreater(slide.shapes[-1].top, slide.shapes[-2].top)

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
    def test_pdf(self):
        with patch.object(library, "_fetch", return_value=template(True)) as get:
            data = self.render(PowerPointLayout(template_file_id="abc"))
            get.assert_called_once_with("webui/api/v1/files/abc/content", headers={"Authorization": "Bearer test"})
        report, preview = inspect_pdf(convert_to_pdf(data, "pptx"), data, "pptx")
        self.assertEqual(report["page_count"], 4)
        self.assertEqual(report["warnings"], [])
        self.assertTrue(preview.getvalue().startswith(b"\x89PNG"))


class TemplateProtocolTests(unittest.IsolatedAsyncioTestCase):
    async def test_library_workflow(self):
        from fastmcp import Client
        import server
        self.enterContext(patch.object(library, "PERSONAL", Path(self.enterContext(TemporaryDirectory()))))
        self.enterContext(patch("server.get_http_headers", return_value={"authorization": "Bearer test"}))
        self.enterContext(patch("utils.request_guard.get_user_id", return_value="alice"))
        self.enterContext(patch.object(library, "download_web_template", return_value=BytesIO(template())))
        publish = self.enterContext(patch.object(tool, "publish_office", return_value="ok"))
        async with Client(server.mcp) as client:
            await client.call_tool("save_design_asset", {"template_url": "https://example.org/a.pptx",
                                                         "file_name": "Web.pptx"})
            assets = (await client.call_tool("list_design_assets", {})).data
            self.assertIn("Web.pptx", assets["powerpoint_templates"])
            layout = {"template_name": "Web.pptx"}
            info = (await client.call_tool("inspect_powerpoint_template", {"layout": layout})).data
            self.assertIn("Bericht", [item["name"] for item in info["layouts"]])
            await client.call_tool("generate_powerpoint", {"body": {"layout": layout, "file_name": "Demo",
                                   "slides": [{"title": "Plan", "bullets": ["Start"], "layout_name": "Bericht"}]}})
            self.assertEqual(Presentation(publish.call_args.args[0]).slides[0].slide_layout.name, "Bericht")
