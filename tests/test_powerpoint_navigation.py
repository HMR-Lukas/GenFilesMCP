import unittest
from hashlib import sha256

from pptx import Presentation
from pydantic import ValidationError

from tests.test_powerpoint_reports import render, prices
from tools.powerpoint_edit import AddSlide, EditPresentation, prepare_edit
from utils.powerpoint_models import Slide


def destinations(slide):
    return [(s.text, s.click_action.target_slide.shapes.title.text)
            for s in slide.shapes if s.has_text_frame and s.click_action.target_slide is not None]


class NavigationTests(unittest.TestCase):
    def test_auto_agenda_after_pagination(self):
        agenda = Slide(title="Agenda", kind="agenda", auto_agenda=True)
        deck = Presentation(render([agenda, Slide(title="Products", kind="section"), prices(14),
                                    Slide(title="Results", kind="section")]))
        self.assertGreater(len(deck.slides), 4)
        self.assertEqual(destinations(deck.slides[0]), [
            ("01", "Products"), ("Products", "Products"), ("02", "Results"), ("Results", "Results")])
        self.assertFalse(agenda.items)

    def test_manual_links_and_static_entries(self):
        for layout in ("index", "agenda"):
            agenda = Slide(title="Overview", kind="agenda", composition=layout, items=[
                {"label": "End", "text": "Further reading", "target_slide": 4},
                {"label": "Start", "target_slide": 1}, {"label": "Discussion"}])
            deck = Presentation(render([Slide(title="Welcome"), agenda, prices(14), Slide(title="More")]))
            self.assertEqual(destinations(deck.slides[1]), [
                ("01", "More"), ("End", "More"), ("Further reading", "More"),
                ("02", "Welcome"), ("Start", "Welcome")])

    def test_continued_agenda(self):
        sections = [Slide(title=str(n) * 40, kind="section") for n in range(1, 5)]
        deck = Presentation(render([Slide(title="Plan", kind="agenda", auto_agenda=True), *sections]))
        self.assertEqual(destinations(deck.slides[1])[0], ("03", "3" * 40))
        self.assertEqual(len(deck.slides), 6)

    def test_move_preserves_links_and_delete_protects_targets(self):
        source = render([Slide(title="Plan", kind="agenda", auto_agenda=True),
                         Slide(title="First", kind="section"), Slide(title="Second", kind="section")])
        version = sha256(source.getbuffer()).hexdigest()
        body = EditPresentation(file_id="abc", file_name="Copy", expected_version=version,
                                changes=[{"op": "move", "slide": 3, "position": 2}])
        _, report = prepare_edit(source, body, {}, "")
        body.preview_id = report["preview_id"]
        body.preview_only = False
        output, _ = prepare_edit(source, body, {}, "")
        deck = Presentation(output)
        self.assertEqual(deck.slides[1].shapes.title.text, "Second")
        self.assertEqual(destinations(deck.slides[0])[-1], ("Second", "Second"))
        delete = EditPresentation(file_id="abc", file_name="Copy", expected_version=version,
                                  changes=[{"op": "delete", "slide": 3}])
        with self.assertRaisesRegex(ValueError, "links to this slide"):
            prepare_edit(source, delete, {}, "")

    def test_invalid_navigation(self):
        for index in (1, 3):
            agenda = Slide(title="Plan", kind="agenda", items=[
                {"label": "A", "target_slide": index}, {"label": "B"}])
            with self.assertRaisesRegex(ValueError, "target_slide"):
                render([agenda, Slide(title="End")])
        with self.assertRaises(ValidationError):
            AddSlide(op="add", content=agenda)
        with self.assertRaises(ValidationError):
            Slide(title="Test", kind="summary", items=[{"label": "A", "target_slide": 2}])
        auto = Slide(title="Plan", kind="agenda", auto_agenda=True)
        with self.assertRaisesRegex(ValueError, "section titles"):
            render([auto])
