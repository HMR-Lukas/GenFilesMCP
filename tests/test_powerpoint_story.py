import json
from io import BytesIO
from unittest import TestCase, IsolatedAsyncioTestCase
from unittest.mock import patch

from pptx import Presentation
from pydantic import ValidationError

from tests.test_powerpoint_reports import prices, chart
from tools import powerpoint_tool as tool
from tools.powerpoint_edit import AddSlide
from utils.powerpoint_models import Slide, PowerPointLayout
from utils.powerpoint_story import Story, plan_story


def brief(**options):
    return Story(audience="Management", goal="Select the pilot", **options)


class StoryTests(TestCase):
    def generate(self, slides, story, **layout):
        with patch.object(tool, "publish_office", side_effect=lambda src, *a, **k: src) as publish:
            source = tool.generate_powerpoint(slides, "Test", {}, "", False, "", quality_check=True,
                                              layout=PowerPointLayout(**layout), story=story)
        if isinstance(source, str):
            raise ValueError(source)
        return Presentation(source), publish.call_args.kwargs["story_report"]

    def test_planner(self):
        for arc, end in [("decision", "decision"), ("pitch", "ask"), ("briefing", "next_steps"),
                         ("training", "recap")]:
            for count in (2, 3, 5, 7, 12, 100):
                pages = plan_story(brief(arc=arc, duration_minutes=3), count)["outline"]
                self.assertEqual(len(pages), count)
                self.assertEqual(pages[0]["role"], "opening")
                self.assertEqual(pages[-1]["role"], end)
                self.assertEqual(sum(p["seconds"] for p in pages), 180)
                self.assertGreater(min(p["seconds"] for p in pages), 0)

    def test_headlines_notes_and_input_immutability(self):
        slides = [Slide(title="Pilot"), Slide(title="Sales", chart=chart("column")),
                  Slide(title="Choice", takeaway="Test both locations", notes="My own wording.")]
        deck, report = self.generate(slides, brief(arc="decision", language="en"))
        title = deck.slides[1].shapes.title.text
        self.assertIn("Nord 45", title)
        self.assertIn("55", title)
        self.assertEqual(deck.slides[2].shapes.title.text, "Test both locations")
        self.assertIn("Goal for Management", deck.slides[0].notes_slide.notes_text_frame.text)
        self.assertIn("Next – Test both locations", deck.slides[1].notes_slide.notes_text_frame.text)
        self.assertEqual(deck.slides[2].notes_slide.notes_text_frame.text, "My own wording.")
        self.assertEqual(report["slides"][-1]["notes"], "provided")
        self.assertEqual(slides[1].title, "Sales")
        self.assertFalse(slides[0].notes)

    def test_agenda_and_continuations(self):
        slides = [Slide(title="Start"), Slide(title="Plan", kind="agenda", auto_agenda=True),
                  Slide(title="Sorten", kind="section"), prices(14), Slide(title="Budget", kind="section"),
                  Slide(title="End")]
        deck, report = self.generate(slides, brief(arc="pitch", duration_minutes=6))
        records = report["slides"]
        self.assertEqual(len(records), len(deck.slides))
        self.assertEqual(records[-1]["start_seconds"] + records[-1]["seconds"], 360)
        self.assertEqual(records[-1]["role"], "ask")
        self.assertEqual([r["role"] for r in records if r["input_slide"] == 4], ["solution"] * 3)
        self.assertEqual(deck.slides[3].notes_slide.notes_text_frame.text, "Intern")
        self.assertIn("Spalten vergleichen", deck.slides[4].notes_slide.notes_text_frame.text)
        self.assertTrue(any(s.click_action.target_slide == deck.slides[-2] for s in deck.slides[1].shapes))

    def test_variation_overrides_and_review(self):
        slides = [Slide(title="Start"), *[Slide(title="Overview", text="Some prose.") for _ in range(3)],
                  Slide(title="End", story_role="ask", composition="prose", text="Call us.")]
        deck, report = self.generate(slides, brief(speaker_notes=False))
        self.assertEqual(report["slides"][-1]["role"], "ask")
        self.assertEqual(report["slides"][-1]["layout"], "prose")
        self.assertEqual(len({s["layout"] for s in report["slides"][1:4]}), 3)
        self.assertIn("repeated_title", [w["code"] for w in report["warnings"]])
        self.assertFalse(any(s.has_notes_slide for s in deck.slides))

    def test_invalid_requests(self):
        with self.assertRaises(ValidationError):
            AddSlide(op="add", content=Slide(title="Test", takeaway="Ignored"))
        with self.assertRaises(ValueError):
            self.generate([Slide(title="A")], brief())
        with self.assertRaises(ValueError):
            plan_story(brief(duration_minutes=1), 100)

    def test_report_in_response(self):
        with patch("utils.office_export.get_user_id", return_value="user"), \
                patch("utils.office_export.upload_file", return_value=('{"url":"ok"}', {})), \
                patch("utils.office_export.convert_to_pdf", return_value=BytesIO()), \
                patch("utils.office_export.inspect_pdf", return_value=({"status": "no_issues_detected"}, None)):
            output = json.loads(tool.generate_powerpoint([Slide(title="A"), Slide(title="A")],
                                "Demo", {}, "", False, "", quality_check=True, story=brief(), repair_layout=False))
        self.assertEqual(output["quality"]["status"], "review")
        self.assertEqual(output["quality"]["story"]["warnings"][0]["code"], "repeated_title")


class ProtocolTests(IsolatedAsyncioTestCase):
    async def test_plan_and_generate(self):
        from fastmcp import Client
        import server
        self.enterContext(patch("server.get_http_headers", return_value={"authorization": "Bearer test"}))
        self.enterContext(patch("utils.request_guard.get_user_id", return_value="alice"))
        publish = self.enterContext(patch.object(tool, "publish_office", return_value="ok"))
        async with Client(server.mcp) as client:
            response = await client.call_tool("plan_powerpoint_story", {
                "story": brief(arc="training").model_dump(), "slide_count": 3})
            plan = response.data
            self.assertEqual(plan["outline"][-1]["role"], "recap")
            publish.assert_not_called()
            await client.call_tool("generate_powerpoint", {"body": {
                "file_name": "Kurs", "story": plan["story"], "quality_check": True,
                "slides": [{"title": t} for t in ("Start", "Aufgabe", "Ende")]}})
        self.assertEqual(publish.call_args.kwargs["story_report"]["slides"][1]["role"], "practice")
