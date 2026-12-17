from io import BytesIO
import json
from pathlib import Path
import shutil
import unittest
from unittest.mock import patch

from pptx import Presentation
from pptx.util import Inches
from pydantic import ValidationError

from tools import powerpoint_tool as tool
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.powerpoint_quality import TemplateExpectation, compare_template, template_signature
from utils.pydantic_models_endpoints import GeneratePowerPointRequest


def example():
    path = Path(__file__).resolve().parents[1] / "src/powerpoint_examples/phase7.json"
    return GeneratePowerPointRequest.model_validate_json(path.read_bytes())


def generate(slides, layout, check=True):
    return tool.generate_powerpoint(slides, "Test", {"headers": "Bearer test"}, "local", False, "",
                                    quality_check=check, layout=layout)


class SectionTests(unittest.TestCase):
    def test_validation(self):
        for kind, items in (("swot", 3), ("comparison", 1), ("kpi", 2), ("process", 7), ("auto", 1)):
            with self.assertRaises(ValidationError):
                Slide(title="T", kind=kind, items=[{"label": "A"}] * items)
        with self.assertRaises(ValidationError):
            Slide(title="T", kind="section", bullets=["A"])

    def test_default_and_template(self):
        body = example()
        for layout in (PowerPointLayout(), body.layout):
            original = Presentation()
            original.slide_layouts[1].placeholders[1].left = Inches(1.3)
            with patch.object(tool, "load_powerpoint_template", return_value=original), \
                    patch.object(tool, "publish_office") as publish:
                generate(body.slides, layout)
            deck = Presentation(publish.call_args.args[0])
            self.assertEqual(len(deck.slides), len(body.slides))
            for slide, spec in zip(deck.slides, body.slides):
                texts = [s.text for s in slide.shapes if s.has_text_frame]
                self.assertIn(spec.title, texts)
                for item in spec.items:
                    for part in (item.label, item.text, item.value):
                        if part:
                            self.assertIn(part, texts)
            if layout.uses_template:
                report = publish.call_args.kwargs["template_check"]
                self.assertEqual(report["warnings"], [])
                self.assertEqual(report["layouts"][2], "Section Header")
                self.assertEqual(report["layouts"][6], "Two Content")
                self.assertEqual(deck.slides[3].shapes[1].left, Inches(1.3))
                self.assertEqual(deck.slides[6].shapes[4].left, original.slide_layouts[3].placeholders[2].left)

    def test_design_changed(self):
        deck = Presentation()
        dimensions = deck.slide_width, deck.slide_height
        layout = deck.slide_layouts[1]
        signature = template_signature(layout)
        slide = deck.slides.add_slide(layout)
        content = slide.shapes.add_textbox(Inches(6), Inches(3), Inches(1), Inches(1))
        layout.slide_master.shapes[0].left = Inches(2)
        deck.slide_width = Inches(12)
        data = BytesIO()
        deck.save(data)
        ref = TemplateExpectation(signature, layout.name, regions=[(0, 0, Inches(4), Inches(5))],
                                  content_ids={content.shape_id})
        report = compare_template(data, dimensions, [ref])
        self.assertEqual({w["code"] for w in report["warnings"]},
                         {"template_page_size_changed", "template_design_changed", "template_content_bounds"})

    def test_blank_layout_warning(self):
        spec = Slide(title="Test", bullets=["A"], layout_name="Blank")
        with patch.object(tool, "load_powerpoint_template", return_value=Presentation()), \
                patch("utils.office_export.get_user_id", return_value="me"), \
                patch("utils.office_export.convert_to_pdf", return_value=BytesIO()), \
                patch("utils.office_export.inspect_pdf", return_value=({"status": "no_issues_detected"}, None)), \
                patch("utils.office_export.upload_file", return_value=('{"file_path_download":"ok"}', {})):
            report = json.loads(generate([spec], PowerPointLayout(template_file_id="test")))["quality"]
        self.assertEqual(report["status"], "review")
        self.assertEqual(report["template"]["warnings"][0]["roles"], ["title", "content"])

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
    def test_rendered_sections(self):
        body = example()
        for layout in (body.layout, PowerPointLayout(font_name="Carlito")):
            with self.subTest(template=layout.uses_template), \
                    patch.object(tool, "load_powerpoint_template", return_value=Presentation()), \
                    patch("utils.office_export.get_user_id", return_value="me"), \
                    patch("utils.office_export.upload_file", return_value=('{"url":"ok"}', {})):
                report = json.loads(generate(body.slides, layout))["quality"]
                if layout.uses_template:
                    self.assertEqual(report["template"]["status"], "matched")
                self.assertEqual(report["page_count"], len(body.slides))
                self.assertEqual(report["warnings"], [])
