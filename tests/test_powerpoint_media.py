from base64 import b64encode
from io import BytesIO
import os
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pydantic import ValidationError

from tools import powerpoint_tool as tool
from tools.powerpoint_edit import AddSlide, PictureEdit
from utils import powerpoint_media as media
from utils.powerpoint_models import PowerPointLayout, Slide, SlideImage
from utils.powerpoint_quality import check_slides
from utils.powerpoint_photo import focus_point, offsets, overlay, photo_style


def photo():
    im = Image.new("RGB", (480, 200), "white")
    ImageDraw.Draw(im).rectangle((355, 60, 423, 160), "red")
    buf = BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    return buf


def render(slides, **layout):
    with patch.object(tool, "publish_office", side_effect=lambda src, *a, **k: src):
        result = tool.generate_powerpoint(slides, "Test", {}, "", False, "", layout=PowerPointLayout(**layout))
        if isinstance(result, str):
            raise ValueError(result)
        return result


class MediaTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(patch.dict(os.environ, GENFILES_PHOTO_PROVIDER="off", GENFILES_IMAGE_MODEL="",
                                     GENFILES_IMAGE_API_KEY="", GENFILES_PEXELS_KEY=""))

    def test_icon_library_and_fallback(self):
        self.assertIn("coffee", media.media_options("coff")["icons"])
        self.assertGreater(len(media.icons()), 280)
        with patch.object(tool, "download_file") as fetch:
            data = render([Slide(title="Kaffee", images=[{"icon": "coffee", "icon_color": "123456"},
                                                         {"icon": "sun", "caption": "Licht"}])])
            fetch.assert_not_called()
        with ZipFile(data) as package:
            contents = [package.read(name) for name in package.namelist() if name.endswith(".svg")]
            self.assertEqual(len(contents), 2)
            self.assertTrue(any(b"#123456" in s for s in contents))
            self.assertIn(b"MIT License", contents[0])
            self.assertIn(b"svgBlip", package.read("ppt/slides/slide1.xml"))
        slide = Presentation(data).slides[0]
        self.assertEqual(len([s for s in slide.shapes if hasattr(s, "image") and s.image.ext == "png"]), 2)
        with self.assertRaisesRegex(ValueError, "Unknown icon"):
            render([Slide(title="T", image={"icon": "absent-icon-42"})])

    def test_focus_and_mask(self):
        self.assertGreater(focus_point(photo())[0], .65)
        with patch("cv2.CascadeClassifier") as detector:
            detector.return_value.detectMultiScale.return_value = np.array([[10, 65, 50, 50]])
            self.assertLess(focus_point(photo())[0], .2)
        self.assertEqual(offsets((800, 200), (150, 150), "center", (1, .5)), (1, .5))
        with patch.object(tool, "download_file", return_value=photo()) as get:
            slides = [Slide(title="A", image={"id": "p", "shape": "circle", **opts}) for opts in
                      ({}, {"focus": [0, .5]}, {"alignment": "center"}, {"smart_crop": False})]
            deck = Presentation(render(slides))
            get.assert_called_once()
        smart, left, center, off = [s.shapes[-1] for s in deck.slides]
        self.assertGreater(smart.crop_left, center.crop_left)
        self.assertEqual(left.crop_left, 0)
        self.assertEqual(center.crop_left, off.crop_left)
        self.assertEqual(smart.width, smart.height)
        self.assertEqual(smart._element.xpath("./p:spPr/a:prstGeom/@prst"), ["ellipse"])

    def test_tints(self):
        base = Image.new("RGB", (200, 80), "white")
        dark = overlay(base, "dark", "none", None, "FFFFFF")
        self.assertLess(dark.getpixel((100, 40))[0], 120)
        fade = overlay(base, "dark", "left", .8, "FFFFFF")
        self.assertLess(fade.getpixel((0, 40))[0], fade.getpixel((199, 40))[0])
        with Image.open(photo_style(photo(), "monochrome")) as gray:
            self.assertEqual(len(set(gray.getpixel((380, 100)))), 1)

    def test_text_on_light_photo(self):
        for tone, warning in (("original", True), ("auto", False)):
            with patch.object(tool, "download_file", return_value=photo()):
                deck = render([Slide(title="Forest", background_image={"id": "p", "tone": tone})])
            warnings = []
            check_slides(deck, warnings, [], [(960, 540, [("Forest", 60, 220, 183, 270)])])
            self.assertEqual(any(w["code"] == "possible_low_photo_contrast" for w in warnings), warning)

    def test_sources_and_limits(self):
        url = "https://example.org/a.jpg?token=private"
        with patch.object(tool, "download_web_image", return_value=photo()):
            slide = Slide(title="A", notes="Keep", image={"url": url, "credit": "Studio"})
            deck = Presentation(render([slide, slide], image_credits=True))
        self.assertEqual(len(deck.slides), 3)
        notes = deck.slides[0].notes_slide.notes_text_frame.text
        self.assertIn("Keep", notes)
        self.assertIn("Studio", notes)
        self.assertNotIn("private", notes)
        self.assertIn("1, 2", deck.slides[2].shapes[1].text)
        with patch.object(media, "_api") as api:
            with self.assertRaisesRegex(ValueError, "disabled"):
                render([Slide(title="A", image={"search": "forest"})])
            with self.assertRaisesRegex(ValueError, "disabled"):
                render([Slide(title="A", image={"prompt": "mountains"})])
            with self.assertRaisesRegex(ValueError, "four"):
                render([Slide(title="A", image={"prompt": f"mountain {i}"}) for i in range(5)])
            api.assert_not_called()

    def test_search_and_generation(self):
        results = {"results": [{"license": "by"}, {"license": "cc0", "creator": "Studio",
                   "url": "https://example.org/test.png", "foreign_landing_url": "https://example.org/1"}]}
        with patch.dict(os.environ, GENFILES_PHOTO_PROVIDER="openverse"), \
                patch.object(media, "_api", return_value=results) as api, \
                patch.object(media, "download_web_image", return_value=photo()) as fetch:
            slide = Slide(title="Hidden title", image={"search": "coffee cup"})
            deck = Presentation(render([slide, slide]))
            api.assert_called_once()
            self.assertNotIn("Hidden", str(api.call_args))
            fetch.assert_called_once_with("https://example.org/test.png")
            self.assertIn("Studio", deck.slides[0].notes_slide.notes_text_frame.text)
        with patch.dict(os.environ, GENFILES_IMAGE_MODEL="test", GENFILES_IMAGE_API_KEY="test-key"), \
                patch.object(media, "_api", return_value={"data": [{"b64_json": b64encode(photo().getvalue())}]}) as api:
            render([Slide(title="Private", image={"prompt": "Coffee cup"})])
            self.assertEqual(api.call_args.kwargs["payload"], {"model": "test", "prompt": "Coffee cup", "n": 1})
            self.assertNotIn("test-key", str(media.media_options()))

    def test_pexels_key_stays_with_api(self):
        results = {"photos": [{"src": {"large2x": "https://images.example.org/test.jpg"},
                               "photographer": "Studio", "url": "https://example.org/studio"}]}
        with patch.dict(os.environ, GENFILES_PHOTO_PROVIDER="pexels", GENFILES_PEXELS_KEY="photo-key"), \
                patch.object(media, "_api", return_value=results) as api, \
                patch.object(media, "download_web_image", return_value=photo()) as fetch:
            data, credit = media.provider_image(SlideImage(search="mountain"))
            self.assertEqual(api.call_args.kwargs["auth"], "photo-key")
            fetch.assert_called_once_with("https://images.example.org/test.jpg")
            self.assertNotIn("photo-key", credit)
            self.assertIn("Studio (Pexels)", credit)
            self.assertGreater(len(data.getvalue()), 1)

    def test_invalid_sources_and_edits(self):
        for spec in ({"icon": "coffee", "url": "https://example.org"}, {"icon": "../a"},
                     {"id": "a", "focus": [0, 2]}, {"id": "a", "prompt": "xxxx"}, {"icon_color": "FF0000"}):
            with self.assertRaises(ValidationError):
                SlideImage(**spec)
        with self.assertRaises(ValidationError):
            AddSlide(op="add", content={"title": "X", "image": {"prompt": "test"}})
        with self.assertRaises(ValidationError):
            PictureEdit(op="picture", slide=1, shape_id=1, image={"search": "Wald"})
