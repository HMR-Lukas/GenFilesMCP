from io import BytesIO
import json
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.oxml.ns import qn
from pptx.shapes.picture import Picture
from pydantic import ValidationError

from tools import powerpoint_tool as tool
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.powerpoint_quality import check_slides


def photo(width=900, height=400):
    source = BytesIO()
    Image.new("RGB", (width, height), "teal").save(source, "PNG")
    source.seek(0)
    return source


def pictures(slide):
    return [s for s in slide.shapes if isinstance(s, Picture)]


def gallery(count=4, **options):
    return Slide(title="Galerie", images=[{"id": "test", "fit": "cover", "caption": f"Foto {i}"}
                                          for i in range(count)], **options)


class ImageTests(unittest.TestCase):
    def setUp(self):
        self.download = self.enterContext(patch.object(tool, "download_file", return_value=photo()))

    def render(self, *slides, template=None):
        layout = PowerPointLayout(template_file_id="abc") if template else PowerPointLayout()
        with patch.object(tool, "load_powerpoint_template", return_value=template), \
                patch.object(tool, "publish_office") as publish:
            result = tool.generate_powerpoint(slides, "Test", {}, "", False, "", quality_check=True, layout=layout)
        if not publish.called:
            self.fail(result)
        if template:
            self.assertEqual(publish.call_args.kwargs["template_check"]["warnings"], [])
        return publish.call_args.args[0]

    def test_gallery_and_cache(self):
        data = self.render(*(gallery(i) for i in range(2, 7)), gallery(3, gallery_columns=1))
        self.download.assert_called_once()
        with ZipFile(data) as package:
            self.assertEqual(len([n for n in package.namelist() if n.startswith("ppt/media/")]), 1)
        deck = Presentation(data)
        for count, slide in zip([2, 3, 4, 5, 6, 3], deck.slides):
            self.assertEqual(len(pictures(slide)), count)
            self.assertEqual(sum(s.has_text_frame and s.text.startswith("Foto") for s in slide.shapes), count)
        self.assertEqual(len({p.left for p in pictures(deck.slides[-1])}), 1)
        warnings, skipped = [], []
        check_slides(data, warnings, skipped)
        self.assertEqual((warnings, skipped), ([], []))

    def test_gallery_placeholders(self):
        template = Presentation()
        layout = template.slide_layouts[3]
        for idx in (1, 2):
            layout.placeholders[idx]._element.ph.set("type", "pic")
        deck = Presentation(self.render(gallery(2), template=template))
        slide = deck.slides[0]
        self.assertEqual(slide.slide_layout.name, layout.name)
        for idx in (1, 2):
            pic = slide.placeholders[idx]
            self.assertIsInstance(pic, Picture)
            self.assertEqual(pic.placeholder_format.type, PH.PICTURE)
            self.assertEqual(pic.left, layout.placeholders[idx].left)
            self.assertEqual(pic.width, layout.placeholders[idx].width)
            self.assertLess(pic.height, layout.placeholders[idx].height)
            self.assertGreater(pic.crop_left, 0)

    def test_native_single_contain_and_cover(self):
        self.download.return_value = photo(240, 800)
        data = self.render(*(Slide(title="Foto", image={"id": "abc", "fit": fit, "alt_text": "Baum"})
                             for fit in ("contain", "cover")), template=Presentation())
        first, second = [pictures(s)[0] for s in Presentation(data).slides]
        self.assertTrue(first.is_placeholder and second.is_placeholder)
        self.assertAlmostEqual(first.width / first.height, .3, places=5)
        self.assertEqual(first.crop_top, 0)
        self.assertGreater(second.crop_top, 0)
        self.assertEqual(second._element.nvPicPr.cNvPr.get("descr"), "Baum")
        warnings = []
        check_slides(data, warnings, [])
        self.assertEqual(warnings, [])

    def test_background(self):
        data = self.render(Slide(title="Natur", background_image={"id": "test"}), gallery(2))
        self.download.assert_called_once()
        deck = Presentation(data)
        slide = deck.slides[0]
        self.assertFalse(pictures(slide))
        blip, = slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip")
        image = slide.part.related_part(blip.get(qn("r:embed"))).image
        self.assertAlmostEqual(image.size[0] / image.size[1], deck.slide_width / deck.slide_height, places=2)
        self.assertEqual(pictures(deck.slides[1])[0].image.size, (900, 400))

    def test_invalid_images(self):
        for options in ({"images": [{"id": "a"}]}, {"images": [{"id": "a"}] * 7},
                        {"images": [{"id": "a"}] * 2, "image": {"id": "a"}},
                        {"gallery_columns": 1}, {"background_image": {"id": "a", "width_cm": 3}}):
            with self.assertRaises(ValidationError):
                Slide(title="Test", **options)
        self.download.side_effect = [photo(), BytesIO(b"bad")]
        slide = Slide(title="Test", images=[{"id": "a"}, {"id": "b"}])
        with patch.object(tool, "publish_office") as publish:
            result = tool.generate_powerpoint([slide], "Test", {}, "", False, "")
            self.assertIn("picture 2", json.loads(result)["error"])
            publish.assert_not_called()

    def test_distortion_detected(self):
        deck = Presentation(self.render(gallery(2)))
        pictures(deck.slides[0])[0].width //= 2
        data = BytesIO()
        deck.save(data)
        warnings = []
        check_slides(data, warnings, [])
        self.assertEqual(warnings[0]["code"], "picture_aspect_ratio")

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
    def test_pdf(self):
        with patch("utils.office_export.get_user_id", return_value="me"), \
                patch("utils.office_export.upload_file", return_value=('{"url":"ok"}', {})):
            slides = [Slide(title="Natur", background_image={"id": "test"}), gallery(6)]
            report = json.loads(tool.generate_powerpoint(slides, "Test", {}, "", False, "",
                                quality_check=True, layout=PowerPointLayout(font_name="Carlito")))["quality"]
        self.assertEqual(report["page_count"], 2)
        self.assertEqual(report["warnings"], [])
