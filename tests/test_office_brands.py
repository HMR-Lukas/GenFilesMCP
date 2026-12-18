from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from docx import Document
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from tools import powerpoint_tool as tool
from tools.excel_tool import build_excel
from utils import design_library as library
from utils.brand import Brand
from utils.document_builder import build_docx_from_dict
from utils.excel_design import ExcelLayout
from utils.powerpoint_changes import _existing_style, apply_changes
from tools.powerpoint_edit import EditPresentation
from hashlib import sha256
from utils.powerpoint_design import THEMES, read_theme, legible
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.pydantic_models_endpoints import Sheet


def render(slides, **options):
    with patch.object(tool, "publish_office", side_effect=lambda src, *a, **k: src):
        data = tool.generate_powerpoint(slides, "Test", {}, "", False, "", layout=PowerPointLayout(**options))
    if isinstance(data, str):
        raise ValueError(data)
    return Presentation(data)


def sample():
    return [Slide(title="Plan", subtitle="2026"),
            Slide(title="Vertrieb", text="Im Mai stieg der Absatz.", chart={
                "categories": ["April", "Mai"], "series": [{"name": "Absatz", "values": [120, 146]}]}),
            Slide(title="Preise", table={"headers": ["Land", "Preis"], "rows": [["DE", 15]]})]


class BrandTests(unittest.TestCase):
    def setUp(self):
        base = Path(self.enterContext(TemporaryDirectory()))
        self.folder = base / "shared" / "templates"
        self.folder.mkdir(parents=True)
        self.enterContext(patch.object(library, "SHARED", self.folder.parent))
        self.enterContext(patch.object(library, "PERSONAL", base / "private"))
        self.owner = self.enterContext(patch.object(library, "session_owner", return_value="one"))
        self.name = "Muster.brand.json"
        self.brand = Brand(accent_color="#743291", font_name="Carlito", heading_font="Caladea",
                           chart_colors=["#037877", "824811"])

    def test_scoped_profile_and_logo_across_formats(self):
        stream = BytesIO()
        Image.new("RGB", (72, 30), "teal").save(stream, "PNG")
        with patch.object(library, "_fetch", return_value=stream.getvalue()):
            library.save_asset({"headers": "Bearer test"}, "", brand=self.brand, file_name=self.name, logo_file_id="img")
        assets = library.list_assets("one")
        self.assertIn(self.name, assets["brands"])
        self.assertNotIn(self.name, assets["templates"])
        self.assertIn("dark", assets["powerpoint_presets"])
        options = {"brand_name": self.name}
        word = Document(build_docx_from_dict({"layout": options, "include_cover": True, "file_name": "T"},
                                             BytesIO(), {}, ""))
        self.assertEqual(len(word.inline_shapes), 1)
        word = Document(build_docx_from_dict({"layout": options, "include_cover": False}, BytesIO(), {}, ""))
        self.assertEqual(len(word.inline_shapes), 0)
        deck = render(sample(), **options)
        self.assertEqual(read_theme(deck)["chart_colors"][0], "037877")
        for slide in deck.slides:
            self.assertEqual(sum(s.shape_type == MSO_SHAPE_TYPE.PICTURE for s in slide.shapes), 1)
            self.assertEqual(slide.shapes.title.text_frame.paragraphs[0].font.name, "Caladea")
        saved = BytesIO()
        deck.save(saved)
        body = EditPresentation(file_id="abc", file_name="Copy",
                                expected_version=sha256(saved.getvalue()).hexdigest(),
                                changes=[{"op": "add", "content": {"title": "Ende", "text": "Test"}}])
        edited, _ = apply_changes(saved, body, {}, "")
        self.assertIn("GenFiles brand logo", [s.name for s in Presentation(edited).slides[-1].shapes])
        design = library.load_excel_design(ExcelLayout(**options), {}, "")
        self.assertEqual(design.header_color, "743291")
        for start, expected in (("A4", 1), ("A1", 0)):
            sheet = Sheet(name="Test", start=start, headers=["Name"], rows=[["A"]])
            book = load_workbook(build_excel([sheet], design))
            self.assertEqual(len(book.active._images), expected)
        self.owner.return_value = "two"
        with self.assertRaisesRegex(ValueError, "Unknown"):
            library.load_brand(self.name, {}, "")

    def test_overrides_and_invalid_profiles(self):
        (self.folder/self.name).write_text(self.brand.model_dump_json())
        deck = render(sample(), brand_name=self.name, heading_font="Liberation Sans", accent_color="112244")
        self.assertEqual(deck.slides[1].shapes.title.text_frame.paragraphs[0].font.name, "Liberation Sans")
        self.assertEqual(str(deck.slides[2].shapes[-1].table.cell(0, 0).fill.fore_color.rgb), "112244")
        self.assertEqual(library.load_design({"brand_name": self.name, "accent_color": "000000"}, {}, "")[0].accent_color, "000000")
        for payload in ('{"logo_base64":"broken"}', '{"logo_url":"https://example.com"}', '{}'):
            (self.folder/self.name).write_text(payload)
            with self.assertRaises(ValueError):
                library.load_brand(self.name, {}, "")
        with self.assertRaises(ValueError):
            library.load_brand("../x.brand.json", {}, "")

    def test_native_presets_and_insert(self):
        for name, theme in THEMES.items():
            with self.subTest(name=name):
                deck = render(sample(), preset=name)
                native = read_theme(deck)
                self.assertEqual(native["preset"], name)
                self.assertEqual(native["chart_colors"], theme.palette[:6])
                self.assertEqual(native["font_name"], theme.body)
                self.assertEqual(str(deck.slides[1].background.fill.fore_color.rgb), theme.paper)
                self.assertEqual(legible(theme.ink, theme.paper), theme.ink)
                style = _existing_style(deck, "id", Slide(title="Test"))
                self.assertEqual(style.heading_font, theme.heading)
                self.assertEqual(style.text_color, theme.ink)
                self.assertEqual(style.preset, name)
                if name == "dark":
                    self.assertEqual(str(deck.slides[0].background.fill.fore_color.rgb), theme.paper)

    def test_master_is_preserved(self):
        deck = Presentation()
        with patch.object(tool, "load_powerpoint_template", return_value=deck):
            imported = render(sample(), preset="dark", template_name="Original.pptx")
        self.assertEqual(read_theme(imported), {})
        self.assertEqual(imported.slide_width, Inches(10))
        self.assertIsNone(imported.slides[0].shapes.title.text_frame.paragraphs[0].font.name)
