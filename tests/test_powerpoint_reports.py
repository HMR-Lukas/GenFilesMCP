from io import BytesIO
import shutil
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pydantic import ValidationError

from tools import powerpoint_tool as tool
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_changes import chart_info
from utils.powerpoint_data import paginate
from utils.powerpoint_models import Slide, PowerPointLayout
from utils.powerpoint_quality import check_slides


def render(slides, **options):
    with patch.object(tool, "publish_office", side_effect=lambda src, *a, **kwargs: src):
        result = tool.generate_powerpoint(slides, "Test", {}, "", False, "", layout=PowerPointLayout(**options))
        if not isinstance(result, BytesIO):
            raise ValueError(result)
        return result


def chart(kind):
    return {"kind": kind, "categories": ["Nord", "Süd"], "show_values": True,
            "series": [{"name": "Bestellungen", "values": [45, 55], "color": "225588"}]}


def prices(n):
    return Slide(title="Preise", notes="Intern", table={
        "headers": ["Produkt", "Beschreibung", "Preis"], "rows_per_slide": 6,
        "rows": [[f"Tee{i}", "Schwarzer Tee mit Bergamotte", f"{i},90 €"] for i in range(1, n+1)]})


class PresentationReportTests(unittest.TestCase):
    def test_insert_inherits_footer_and_renumbers(self):
        from tools.powerpoint_edit import EditPresentation, prepare_edit
        from hashlib import sha256
        source = render([Slide(title="Start"), prices(3)], footer="Team", slide_numbers=True)
        body = EditPresentation(file_id="abc", file_name="Kopie",
                                expected_version=sha256(source.getbuffer()).hexdigest(),
                                changes=[{"op": "add", "position": 2, "content": {"title": "Plan", "text": "Test"}}])
        _, report = prepare_edit(source, body, {}, "")
        body.preview_id = report["preview_id"]
        body.preview_only = False
        result, _ = prepare_edit(source, body, {}, "")
        deck = Presentation(result)
        for pos in (2, 3):
            shapes = {s.name: s.text for s in deck.slides[pos-1].shapes if s.has_text_frame}
            self.assertEqual(shapes["GenFiles footer"], "Team")
            self.assertEqual(shapes["GenFiles slide number"], str(pos))

    def test_tables_keep_every_row_width_and_header(self):
        deck = Presentation(render([prices(13)], footer="Team", slide_numbers=True))
        self.assertEqual(len(deck.slides), 3)
        seen = []
        widths = []
        for i, slide in enumerate(deck.slides, 1):
            table = next(s.table for s in slide.shapes if s.has_table)
            self.assertEqual(slide.shapes.title.text, f"Preise ({i}/3)")
            self.assertEqual(slide.has_notes_slide, i == 1)
            self.assertEqual(table.cell(0, 0).text, "Produkt")
            self.assertLessEqual(len(table.rows), 7)
            self.assertGreater(len(table.rows), 2)
            widths.append([c.width for c in table.columns])
            self.assertGreater(widths[-1][1], widths[-1][2])
            self.assertEqual(table.cell(1, 2).text_frame.paragraphs[0].alignment, PP_ALIGN.RIGHT)
            self.assertEqual(slide._element.xpath('.//a:fld[@type="slidenum"]/a:t/text()'), [str(i)])
            seen.extend(row.cells[0].text for row in list(table.rows)[1:])
        self.assertEqual(widths[0], widths[1])
        self.assertEqual(widths[1], widths[2])
        self.assertEqual(seen, [f"Tee{i}" for i in range(1, 14)])

    def test_bullets_are_split_without_truncation(self):
        items = [f"Point {i}" for i in range(13)]
        parts = paginate([Slide(title="Plan", bullets=items)], PowerPointLayout())
        self.assertEqual([len(s.bullets) for s in parts], [5, 4, 4])
        self.assertEqual([b for slide in parts for b in slide.bullets], items)

    def test_chart_workbooks_and_text_positions(self):
        for kind in ("pie", "doughnut", "line", "bar", "column"):
            with self.subTest(kind=kind):
                src = render([Slide(title="Stand", chart=chart(kind), text="Ergebnis", visual_side="left")])
                slide = Presentation(src).slides[0]
                body = next(s for s in slide.shapes if s.has_text_frame and s.text == "Ergebnis")
                shape = next(s for s in slide.shapes if s.has_chart)
                self.assertLessEqual(shape.left + shape.width, body.left)
                info = chart_info(shape.chart)
                self.assertTrue(info["editable"])
                self.assertEqual(info["kind"], kind)
                book = load_workbook(BytesIO(shape.chart.part.chart_workbook.xlsx_part.blob))
                self.assertEqual(book.active["B3"].value, 55)
                self.assertEqual(shape.chart.has_legend, kind in ("pie", "doughnut"))

    def test_template_and_column_overrides(self):
        spec = Slide(title="Test", text="Details", table={"headers": ["Name", "Price"], "rows": [["Tea", 5]],
            "column_weights": [1, 2], "column_alignments": ["left", "center"]})
        with patch.object(tool, "load_powerpoint_template", return_value=Presentation()):
            src = render([spec], template_name="test.pptx")
        slide = Presentation(src).slides[0]
        text = next(s for s in slide.shapes if s.has_text_frame and s.text == "Details")
        table = next(s for s in slide.shapes if s.has_table)
        self.assertLessEqual(text.left + text.width, table.left)
        self.assertAlmostEqual(table.table.columns[1].width / table.table.columns[0].width, 2, places=4)
        self.assertEqual(table.table.cell(1, 1).text_frame.paragraphs[0].alignment, PP_ALIGN.CENTER)

    def test_invalid_or_oversized_data(self):
        for spec in ({"table": {"headers": ["Price"], "rows": [[5]], "column_weights": [1, 2]}},
                     {"chart": {**chart("pie"), "series": [{"name": "Units", "values": [0, -1]}]}},
                     {"chart": {**chart("line"), "categories": ["=1+1", "OK"]}},
                     {"bullets": ["A"], "text": "B"}):
            with self.subTest(spec=spec), self.assertRaises(ValidationError):
                Slide(title="A", **spec)
        with self.assertRaisesRegex(ValueError, "100 slides"):
            paginate([prices(100)] * 7, PowerPointLayout())

    def test_detect_misplaced_value_and_missing_category(self):
        src = render([prices(2), Slide(title="Region", chart=chart("column"))])
        slide = Presentation(src).slides[0]
        shape = next(s for s in slide.shapes if s.has_table)
        x = shape.left.pt
        y = shape.top.pt
        words = []
        for i, row in enumerate(shape.table.rows):
            left = x
            for j, cell in enumerate(row.cells):
                value = cell.text if j != 2 or not i else shape.table.cell(3-i, j).text
                words.append((value, left+5, y+5, left+20, y+18))
                left += shape.table.columns[j].width.pt
            y += row.height.pt
        warnings = []
        check_slides(src, warnings, [], [(960, 540, words), (960, 540, [])])
        issue = next(w for w in warnings if w["code"] == "check_slide_cells")
        self.assertEqual(issue["cells"], [{"row": 1, "column": 2}, {"row": 2, "column": 2}])
        self.assertTrue(any(w["code"] == "check_slide_chart_labels" for w in warnings))

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftotext"), "Docker integration")
    def test_rendered_report(self):
        src = render([Slide(title="Bericht", subtitle="Übersicht"),
                      Slide(title="Wachstum", chart=chart("column"), bullets=["Süd liegt vorn"]),
                      Slide(title="Anteil", chart=chart("doughnut")), prices(13)],
                     footer="Übersicht", slide_numbers=True)
        report, _ = inspect_pdf(convert_to_pdf(src, "pptx"), src, "pptx")
        self.assertEqual(report["page_count"], 6)
        self.assertFalse(report["warnings"], report)
        self.assertFalse(report["unverified"], report)
