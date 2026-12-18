from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from tools.powerpoint_edit import EditPresentation, edit_uploaded_powerpoint
from tools.powerpoint_tool import generate_powerpoint
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.powerpoint_quality import check_slides
from utils.powerpoint_repair import candidate_copy, improved, verified_copy


def fixture():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])

    def label(text, x, y, width, height, size):
        frame = slide.shapes.add_textbox(*map(Inches, (x, y, width, height))).text_frame
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.text = text
        for paragraph in frame.paragraphs:
            paragraph.font.size = Pt(size)
            paragraph.font.name = "Carlito"

    label("Standortbericht", .6, .35, 7, .8, 32)
    label("Pilotprojekt\nAuswertung\nEmpfehlung", .6, 2, 4, 1.15, 28)
    picture = BytesIO()
    Image.new("RGB", (300, 200), "#04766C").save(picture, "PNG")
    slide.shapes.add_picture(picture, Inches(4.35), Inches(1.7), Inches(4.5), Inches(3))
    label("September", 8.3, 6, 2, .5, 16)
    deck.slides.add_slide(deck.slide_layouts[0]).shapes.title.text = "Abschluss"
    source = BytesIO()
    deck.save(source)
    source.seek(0)
    return source


def baseline():
    return {"warnings": [{"code": "shape_outside_slide", "slide": 1, "shape_id": 5}],
            "unverified": [], "text": {"missing_tokens": 0}, "page_count": 1,
            "pages_checked": 1, "rasterized_pages": [1]}


class RepairTests(unittest.TestCase):
    def test_candidate_keeps_other_parts(self):
        source = fixture()
        warnings = []
        check_slides(source, warnings, [])
        output, actions = candidate_copy(source, warnings)
        self.assertEqual(len(actions), 3)
        issues = []
        check_slides(output, issues, [])
        self.assertEqual(issues, [])
        with ZipFile(source) as before, ZipFile(output) as after:
            self.assertEqual([n for n in before.namelist() if before.read(n) != after.read(n)],
                             ["ppt/slides/slide1.xml"])
        first = Presentation(output).slides[0]
        self.assertGreaterEqual(first.shapes[1].text_frame.paragraphs[0].font.size.pt, 14)
        self.assertAlmostEqual(first.shapes[2].width / first.shapes[2].height, 1.5)

    def test_pdf_coordinates(self):
        words = [("Standortbericht", 300, 360, 480, 390), ("September", 450, 365, 530, 388)]
        warnings = []
        check_slides(fixture(), warnings, [], [(720, 540, words), (720, 540, [])])
        codes = {w["code"] for w in warnings}
        self.assertIn("rendered_text_overflow", codes)
        self.assertIn("rendered_text_overlap", codes)

    def test_regression_rejected(self):
        before = baseline()
        after = dict(before, warnings=[])
        words = [Counter(["Test"])]
        self.assertTrue(improved(before, after, words, words))
        for changes in ({"unverified": ["slide_geometry_unavailable"]}, {"pages_checked": 0},
                        {"rasterized_pages": []}, {"text": {"missing_tokens": 1}},
                        {"warnings": [{"code": "new_problem"}]}):
            self.assertFalse(improved(before, dict(after, **changes), words, words))
        self.assertFalse(improved(before, after, words, [Counter()]))
        self.assertFalse(improved(before, before, words, words))

    def test_failed_second_render_keeps_original(self):
        source = fixture()
        original = (BytesIO(b"pdf"), baseline(), BytesIO(b"preview"))
        with patch("utils.office_export.convert_to_pdf", side_effect=RuntimeError("busy")):
            data, checked = verified_copy(source, original, None, [])
        self.assertIs(data, source)
        self.assertIs(checked, original)
        self.assertFalse(checked[1]["layout_adjustment"]["applied"])

    def test_disable_on_generate(self):
        with patch("tools.powerpoint_tool.publish_office") as publish:
            generate_powerpoint([Slide(title="Plan")], "Plan", {}, "", False, "", quality_check=True,
                                repair_layout=False)
            self.assertNotIn("pptx_repair", publish.call_args.kwargs)


@unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
class RepairIntegration(unittest.TestCase):
    def test_repair_only_preview_and_publication(self):
        source = fixture()
        body = EditPresentation(file_id="demo", file_name="Copy", expected_version=sha256(source.getvalue()).hexdigest(),
                                repair_layout=True)
        with patch("tools.powerpoint_edit.download_file", return_value=source), \
                patch("tools.powerpoint_edit.publish_office", return_value="{}") as publish:
            preview = edit_uploaded_powerpoint(body, {}, "", False, "")
            publish.assert_not_called()
            self.assertTrue(preview["comparison"]["layout_adjustment"]["applied"], preview)
            body.preview_only = False
            body.preview_id = preview["preview_id"]
            result = edit_uploaded_powerpoint(body, {}, "", False, "")
            self.assertEqual(result["comparison"], preview["comparison"])
            pdf, report, image = publish.call_args.kwargs["checked"]
            self.assertTrue(image.getvalue().startswith(b"\x89PNG"))
            self.assertTrue(pdf.getvalue().startswith(b"%PDF-"))
            self.assertEqual(report["warnings"], [])

    def test_generate_reuses_checked_output(self):
        title = "Standortbericht\nPlanungsstand\nNächste Schritte"
        with patch("utils.office_export.get_user_id", return_value="test"), \
                patch("utils.office_export.upload_file", return_value=('{"url":"ok"}', {})) as upload, \
                patch("utils.office_export.convert_to_pdf", wraps=convert_to_pdf) as convert:
            result = json.loads(generate_powerpoint([Slide(title=title)], "Plan", {}, "", False, "",
                                output_format="both", quality_check=True, layout=PowerPointLayout(font_name="Carlito", adaptive=False)))
            self.assertEqual(convert.call_count, 2)
            report = result["quality"]
            self.assertTrue(report["layout_adjustment"]["applied"], report)
            files = {c.kwargs["file_type"]: c.kwargs["file_data"] for c in upload.call_args_list}
            slide = Presentation(files["pptx"]).slides[0]
            self.assertEqual(slide.shapes.title.text, title)
            self.assertLess(slide.shapes.title.text_frame.paragraphs[0].font.size.pt, 46)
            self.assertEqual(inspect_pdf(files["pdf"], files["pptx"], "pptx")[0]["warnings"], [])

    def test_raster_past_preview(self):
        deck = Presentation()
        for i in range(7):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            if i < 6:
                slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text = str(i)
        data = BytesIO()
        deck.save(data)
        report, _ = inspect_pdf(convert_to_pdf(data, "pptx"), data, "pptx")
        self.assertEqual(report["rasterized_pages"], list(range(1, 8)))
        self.assertNotIn(7, report["preview_pages"])
        self.assertIn({"code": "possibly_blank_page", "pages": [7]}, report["warnings"])
