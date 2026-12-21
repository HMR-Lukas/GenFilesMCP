from collections import Counter
from io import BytesIO
import shutil
import unittest
from unittest.mock import patch

from pptx import Presentation
from pydantic import ValidationError

from tests.test_powerpoint_reports import render, chart
from tools import powerpoint_tool as tool
from tools.powerpoint_edit import AddSlide
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_models import Slide
from utils.powerpoint_quality import inspectable_shapes
from utils.powerpoint_repair import verified_copy
from utils.powerpoint_template import open_template


def box(name, kind, x=5, y=10, w=30, h=20, **options):
    return dict(id=name, type=kind, x=x, y=y, w=w, h=h, **options)


def canvas(*items):
    return Slide(title="Overview", kind="canvas", elements=list(items))


class CanvasTests(unittest.TestCase):
    def test_native_group_and_forward_connector(self):
        spec = canvas(
            dict(id="edge", type="connector", start="a", end="b", path="elbow", group="flow"),
            box("a", "rounded", text="Start", group="flow"),
            box("b", "rectangle", x=55, text="End", group="flow"),
            box("paper", "rectangle", x=0, y=0, w=100, h=100, fill="112255", layer=-1))
        deck = Presentation(render([spec]))
        slide = deck.slides[0]
        self.assertEqual(slide.name, "Overview")
        self.assertEqual(slide.shapes[0].name, "GenFiles canvas paper")
        group = slide.shapes[1]
        self.assertEqual(group.name, "flow")
        edge, a, b = group.shapes
        self.assertEqual(len(inspectable_shapes(slide)), 5)
        self.assertEqual(a.left, round(deck.slide_width * .05))
        self.assertEqual(edge._element.xpath(".//a:stCxn/@id"), [str(a.shape_id)])
        self.assertEqual(edge._element.xpath(".//a:endCxn/@id"), [str(b.shape_id)])
        self.assertEqual(edge._element.xpath(".//a:tailEnd/@type"), ["triangle"])
        self.assertEqual(len({s.shape_id for s in inspectable_shapes(slide)}), 5)

    def test_mixed_media_and_template(self):
        spec = canvas(box("head", "title"), box("icon", "image", x=80, w=15, image={"icon": "coffee"}),
                      box("plot", "chart", y=35, w=45, h=55, chart=chart("column")),
                      box("table", "table", x=55, y=35, w=40, h=55,
                          table={"headers": ["City", "Sales"], "rows": [["Berlin", 28]]}))
        buf = BytesIO()
        Presentation().save(buf)
        deck = open_template(buf.getvalue())
        with patch.object(tool, "load_powerpoint_template", return_value=deck):
            output = render([spec, Slide(title="End")], template_file_id="demo")
        page = Presentation(output).slides[0]
        title, icon, plot, table = page.shapes
        self.assertEqual(title.text, spec.title)
        self.assertTrue(icon.image.blob)
        self.assertIn("Feather Icons", page.notes_slide.notes_text_frame.text)
        self.assertTrue(plot.has_chart)
        self.assertEqual(table.table.cell(1, 0).text, "Berlin")

    def test_reject_invalid_geometry_or_unsafe_edit(self):
        a = box("a", "rectangle")
        for items in ([a, a], [dict(a, x=95)], [dict(a, w=0)], [dict(a, group="solo")],
                      [a, dict(id="line", type="connector", start="a", end="unknown")],
                      [dict(a, group="g"), dict(a, id="b", group="g", layer=2)]):
            with self.subTest(items=items), self.assertRaises(ValidationError):
                canvas(*items)
        with self.assertRaises(ValidationError):
            AddSlide(op="add", content=canvas(box("p", "image", image={"search": "forest"})))
        with self.assertRaises(ValidationError):
            Slide(title="Test", kind="canvas", text="extra", elements=[a])

    def test_failed_contrast_export_keeps_verified_layout(self):
        source = render([canvas(box("text", "text", text="Summary", size=28, color="EEEEEE"))])
        sid = Presentation(source).slides[0].shapes[0].shape_id
        issue = {"code": "rendered_low_contrast", "slide": 1, "shape_id": sid,
                 "foreground": "EEEEEE", "background": "FFFFFF", "ratio": 1.16}
        report = {"page_count": 1, "pages_checked": 1, "rasterized_pages": [1], "unverified": [],
                  "text": {"missing_tokens": 0}, "warnings": [issue, {
                      "code": "rendered_text_overflow", "slide": 1, "shape_id": sid}]}
        words = [Counter(["Summary"])]

        def inspect(*args, page_content):
            page_content.extend(words)
            return dict(report, warnings=[issue]), b"verified"

        with patch("utils.office_export.convert_to_pdf", side_effect=[b"first", ValueError("busy")]), \
                patch("utils.office_export.inspect_pdf", side_effect=inspect):
            doc, (pdf, result, preview) = verified_copy(source, (b"original", report, b"old"), None, words)
        self.assertEqual((pdf, preview), (b"first", b"verified"))
        self.assertEqual(result["warnings"], [issue])
        self.assertEqual(result["layout_adjustment"]["attempts"][-1]["reason"], "verification_failed")
        font = Presentation(doc).slides[0].shapes[0].text_frame.paragraphs[0].font
        self.assertLess(font.size.pt, 28)
        self.assertEqual(str(font.color.rgb), "EEEEEE")

    @unittest.skipUnless(shutil.which("soffice") and shutil.which("pdftoppm"), "Requires LibreOffice and Poppler")
    def test_two_verified_passes(self):
        source = render([canvas(
            box("panel", "rectangle", x=6, y=27, w=32, h=55, fill="342920", layer=-1),
            box("value", "text", x=9, y=34, w=26, h=18, text="+20 %", size=48, bold=True, color="554737"),
            box("note", "text", x=9, y=53, w=25, h=12, text="Juli mit 252 Paketen vor Juni mit 210.",
                size=26, color="FFFFFF"))], preset="luxury")
        pdf = convert_to_pdf(source, "pptx")
        words = []
        report, preview = inspect_pdf(pdf, source, "pptx", page_content=words)
        self.assertEqual(report["visual"]["low_contrast"], 1)
        result, (_, current, _) = verified_copy(source, (pdf, report, preview), None, words)
        self.assertEqual(current["warnings"], [], current)
        attempts = current["layout_adjustment"]["attempts"]
        self.assertEqual([a["stage"] for a in attempts if a["applied"]], ["layout", "contrast"])
        shapes = Presentation(result).slides[0].shapes
        self.assertEqual(str(shapes[1].text_frame.paragraphs[0].font.color.rgb), "FFFFFF")
        self.assertLess(shapes[2].text_frame.paragraphs[0].font.size.pt, 26)
        self.assertEqual(shapes[1].text, "+20 %")
