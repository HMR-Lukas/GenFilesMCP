from io import BytesIO
import shutil
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pydantic import ValidationError

from tests.test_powerpoint_changes import apply
from tests.test_powerpoint_reports import render
from tools import powerpoint_tool as tool
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_changes import chart_info
from utils.powerpoint_models import Slide


def diagram(kind):
    if kind in ("funnel", "pyramid"):
        items = [{"label": label, "value": str(value), "text": "Test"}
                 for label, value in zip(["Kontakt", "Angebot", "Auftrag"], [100, 70, 30])]
    elif kind == "flowchart":
        items = [{"label": text} for text in ["Planen", "Umsetzen", "Prüfen"]]
    else:
        items = [{"label": "Start"}, {"label": "Links"}, {"label": "Rechts"},
                 {"label": "Weiter", "parent": 2}, {"label": "Ende", "parent": 2}]
    return Slide(title=kind, kind=kind, items=items)


KINDS = ("stacked_column", "stacked_bar", "area", "stacked_area", "radar")
DIAGRAMS = ("org_chart", "flowchart", "decision_tree", "funnel", "pyramid")


def chart(kind):
    series = [{"name": "Nord", "values": [15, 20, 25]}, {"name": "Süd", "values": [12, 14, 17]}]
    if kind in ("stacked_column", "stacked_bar"):
        series[1]["point_colors"] = [None, "800000", None]
    return Slide(title=kind, chart={"kind": kind, "categories": ["April", "Mai", "Juni"],
                                    "series": series[:1] if kind == "area" else series,
                                    "show_values": kind in ("stacked_column", "stacked_bar")})


class InfographicTests(unittest.TestCase):
    def test_native_shapes_and_connection_targets(self):
        specs = [diagram(kind) for kind in DIAGRAMS]
        deck = Presentation(render(specs))
        for slide, spec in zip(deck.slides, specs):
            with self.subTest(kind=spec.kind):
                shapes = list(slide.shapes)
                self.assertFalse(any(s.shape_type == MSO_SHAPE_TYPE.PICTURE for s in shapes))
                text = [s.text for s in shapes if s.has_text_frame]
                for item in spec.items:
                    self.assertIn(item.label, "\n".join(text))
                    if item.value:
                        self.assertIn(item.value, text)
                if spec.kind in ("pyramid", "funnel"):
                    bands = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.FREEFORM]
                    self.assertEqual(len(bands), len(spec.items))
                    self.assertEqual(bands[0].width > bands[-1].width, spec.kind == "funnel")
                    continue
                nodes = [s.shape_id for s in shapes if s.name.startswith("GenFiles "+spec.kind)]
                links = [(int(s._element.xpath(".//a:stCxn/@id")[0]), int(s._element.xpath(".//a:endCxn/@id")[0]))
                         for s in shapes if s.shape_type == MSO_SHAPE_TYPE.LINE]
                expected = [(nodes[i-1 if spec.kind == "flowchart" else (item.parent or 1)-1], nodes[i])
                            for i, item in enumerate(spec.items) if i]
                self.assertCountEqual(links, expected)

    def test_edit_chart_and_workbook(self):
        for kind in KINDS:
            with self.subTest(kind=kind):
                spec = chart(kind)
                source = render([spec])
                obj = Presentation(source).slides[0].shapes[-1]
                info = chart_info(obj.chart)
                self.assertTrue(info["editable"], info)
                self.assertEqual(info["kind"], kind)
                data = spec.chart.model_dump(exclude_none=True)
                data["series"][0]["values"][1] = 45
                if kind.startswith("stacked_") and kind != "stacked_area":
                    self.assertEqual(obj.chart.plots[0].overlap, 100)
                    self.assertEqual(str(obj.chart.series[1].points[1].format.fill.fore_color.rgb), "800000")
                    data["series"][1]["point_colors"] = ["DDEE88", None, None]
                result = apply(source, [{"op": "chart", "slide": 1, "shape_id": obj.shape_id, "data": data}])
                updated = Presentation(result).slides[0].shapes[-1].chart
                self.assertEqual(chart_info(updated)["series"][0]["values"][1], 45)
                book = load_workbook(BytesIO(updated.part.chart_workbook.xlsx_part.blob))
                self.assertEqual(book.active["B3"].value, 45)
                if "point_colors" in data["series"][-1]:
                    self.assertEqual(str(updated.series[1].points[0].format.fill.fore_color.rgb), "DDEE88")
                    self.assertEqual(updated.series[1]._element.xpath("./c:dPt/c:idx/@val"), ["0"])

    def test_invalid_layouts(self):
        for kind, parents in (("org_chart", [1, 1]), ("org_chart", [None, 2]), ("org_chart", [None]*6),
                              ("decision_tree", [None, 1, 2]), ("flowchart", [None, 1])):
            with self.subTest(kind=kind, parents=parents), self.assertRaises(ValidationError):
                Slide(title="T", kind=kind, items=[{"label": "A", "parent": p} for p in parents])
        for kind in ("radar", "column", "line"):
            with self.assertRaises(ValidationError):
                Slide(title="T", chart={"kind": kind, "categories": ["A", "B"],
                      "series": [{"name": "N", "values": [1, 2], "point_colors": ["123456"]}]})

    def test_template(self):
        with patch.object(tool, "load_powerpoint_template", return_value=Presentation()):
            data = render([diagram(kind) for kind in DIAGRAMS], template_name="Plan.pptx")
        self.assertEqual(len(Presentation(data).slides), 5)

    @unittest.skipUnless(shutil.which("soffice") and shutil.which("pdftotext"), "Docker integration")
    def test_pdf(self):
        src = render([diagram(kind) for kind in DIAGRAMS] + [chart(kind) for kind in KINDS],
                     preset="dark", slide_numbers=True)
        report, _ = inspect_pdf(convert_to_pdf(src, "pptx"), src, "pptx")
        self.assertEqual(report["page_count"], 10)
        self.assertEqual(report["warnings"], [])
        self.assertEqual(report["unverified"], [])
