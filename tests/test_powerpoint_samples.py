from io import BytesIO
import shutil
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from tools import powerpoint_tool as tool
from utils.office_export import convert_to_pdf
from utils.pdf_inspection import inspect_pdf
from utils.powerpoint_images import add_background
from utils.powerpoint_models import PowerPointLayout, Slide
from utils.powerpoint_samples import describe_samples
from utils.powerpoint_template import open_template
from tests.test_powerpoint_reports import render


def photo(color):
    data = BytesIO()
    Image.new("RGB", (160, 80), color).save(data, "PNG")
    data.seek(0)
    return data


def source():
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    for i in range(2):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.notes_slide.notes_text_frame.text = "PrivateNotes"
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string("FFF7EB")
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(.28), deck.slide_height)
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string("7B3623")
        bar.name = "PrivateBar"
        slide.shapes.add_picture(photo("green"), Inches(11.8), Inches(.2), Inches(1))
        for text, y, size in (("PrivateTitle", .42, 34), ("PrivateBody", 2.0+i, 22), ("PrivateFooter", 6.8, 14)):
            shape = slide.shapes.add_textbox(Inches(1), Inches(y), Inches(9), Inches(.6 if size == 14 else 1.4))
            p = shape.text_frame.paragraphs[0]
            p.text = text
            p.font.name = "Caladea" if size == 34 else "Carlito"
            p.font.size = Pt(size)
            p.font.color.rgb = RGBColor.from_string("7B3623")
            p.font.bold = size == 34
        if i:
            slide.shapes.add_picture(photo("red"), Inches(9), Inches(2), Inches(4))
            add_background(slide, photo("yellow"))
    data = BytesIO()
    deck.save(data)
    return data.getvalue()


def generate(data, slides, **options):
    with patch.object(tool, "load_powerpoint_template", return_value=open_template(data)), \
            patch.object(tool, "publish_office", side_effect=lambda src, *a, **k: src) as publish:
        result = tool.generate_powerpoint(slides, "Test", {}, "", False, "", quality_check=True,
                                          layout=PowerPointLayout(template_name="Plan.pptx", **options))
    if isinstance(result, str):
        raise ValueError(result)
    return result, publish.call_args.kwargs["template_check"]


class SampleTests(unittest.TestCase):
    def test_metadata_and_safe_design_transfer(self):
        data = source()
        result = describe_samples(open_template(data))
        self.assertEqual(result["total"], 2)
        self.assertEqual(result["samples"][0]["logos"], 1)
        self.assertEqual(result["samples"][0]["fonts"]["title"]["size_pt"], 34)
        self.assertNotIn("Private", str(result))
        output, check = generate(data, [Slide(title="Umsatz", text="Neue Daten")], footer="Team")
        self.assertEqual(check["sample_slides"], [1])
        self.assertEqual(check["warnings"], [])
        slide = Presentation(output).slides[0]
        self.assertEqual(str(slide.background.fill.fore_color.rgb), "FFF7EB")
        labels = {s.text: s for s in slide.shapes if s.has_text_frame}
        self.assertEqual(labels["Umsatz"].left, Inches(1))
        self.assertEqual(labels["Umsatz"].text_frame.paragraphs[0].font.name, "Caladea")
        self.assertEqual(labels["Neue Daten"].top, Inches(2))
        self.assertEqual(labels["Team"].top, Inches(6.8))
        self.assertIn("GenFiles template decoration", [s.name for s in slide.shapes])
        with ZipFile(output) as package:
            self.assertFalse(any(b"Private" in package.read(n) for n in package.namelist()))
            self.assertEqual(len([n for n in package.namelist() if n.startswith("ppt/media/")]), 1)

    def test_selection_and_overrides(self):
        data = source()
        spec = Slide(title="Test", text="Neu", sample_slide=2)
        output, check = generate(data, [spec], heading_font="Arial", sample_backgrounds=True)
        self.assertEqual(check["sample_slides"], [2])
        slide = Presentation(output).slides[0]
        labels = {s.text: s for s in slide.shapes if s.has_text_frame}
        self.assertEqual(labels["Neu"].top, Inches(3))
        self.assertEqual(labels["Test"].text_frame.paragraphs[0].font.name, "Arial")
        self.assertTrue(slide._element.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill"))
        with self.assertRaisesRegex(ValueError, "sample_slide"):
            generate(data, [spec], template_mode="master")
        with self.assertRaisesRegex(ValueError, "sample_slide"):
            generate(data, [Slide(title="A", sample_slide=5)])
        output, check = generate(data, [Slide(title="A", text="B")], template_mode="master")
        self.assertEqual(check["sample_slides"], [None])
        self.assertFalse(any(s.name.startswith("GenFiles template") for s in Presentation(output).slides[0].shapes))

    def test_gallery_reuses_geometry_only(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        for x in (1, 5):
            slide.shapes.add_picture(photo("red"), Inches(x), Inches(3), Inches(3.5))
        data = BytesIO()
        deck.save(data)
        spec = Slide(title="Pictures", images=[{"id": "test", "fit": "cover"}]*2)
        with patch.object(tool, "download_file", return_value=photo("blue")):
            output, report = generate(data.getvalue(), [spec])
        self.assertEqual(report["sample_slides"], [1])
        pics = [s for s in Presentation(output).slides[0].shapes if hasattr(s, "image")]
        self.assertEqual([p.left for p in pics], [Inches(1), Inches(5)])
        self.assertTrue(all(p.image.blob == photo("blue").getvalue() for p in pics))

    def test_native_number_and_explicit_disable(self):
        data = render([Slide(title="Plan", text="Hello")], slide_numbers=True).getvalue()
        for options, enabled in (({}, True), ({"slide_numbers": False}, False)):
            output, _ = generate(data, [Slide(title="Titel", text="Text")], **options)
            numbers = Presentation(output).slides[0]._element.xpath(".//a:fld[@type='slidenum']/a:t/text()")
            self.assertEqual(numbers, ["1"] if enabled else [])

    def test_sample_columns_and_pagination(self):
        data = render([Slide(title="Sample", table={"headers": ["A", "B"],
                       "column_weights": [3, 1], "rows": [["A", 1], ["B", 2]]})]).getvalue()
        spec = Slide(title="Data", table={"headers": ["Product", "Price"], "rows": [["A", i] for i in range(10)]})
        output, check = generate(data, [spec])
        deck = Presentation(output)
        self.assertGreater(len(deck.slides), 1)
        self.assertEqual(check["sample_slides"], [1]*len(deck.slides))
        numbers = []
        for slide in deck.slides:
            table = slide.shapes[-1].table
            self.assertAlmostEqual(table.columns[0].width/table.columns[1].width, 3, places=4)
            numbers.extend(row.cells[1].text for row in list(table.rows)[1:])
        self.assertEqual(numbers, [str(i) for i in range(10)])
        spec.table.column_weights = [1, 1]
        output, _ = generate(data, [spec])
        cols = Presentation(output).slides[0].shapes[-1].table.columns
        self.assertAlmostEqual(cols[0].width/cols[1].width, 1, places=4)

    def test_table_and_chart_use_new_data_only(self):
        data = render([Slide(title="PrivateTitle", table={"headers": ["PrivateHeader"], "rows": [["PrivateValue"]]}),
                       Slide(title="PrivateTitle", chart={"categories": ["PrivateLabel"], "series": [
                           {"name": "PrivateSeries", "values": [1337], "color": "AB3412"}]})],
                      preset="corporate").getvalue()
        output, check = generate(data, [Slide(title="T", table={"headers": ["Menge"], "rows": [[16]]}),
                                         Slide(title="C", chart={"categories": ["Mai"],
                                             "series": [{"name": "Umsatz", "values": [42]}]})])
        self.assertEqual(check["sample_slides"], [1, 2])
        deck = Presentation(output)
        cell = deck.slides[0].shapes[-1].table.cell(0, 0)
        self.assertEqual(str(cell.fill.fore_color.rgb), "145DA0")
        series = deck.slides[1].shapes[-1].chart.series[0]
        self.assertEqual(str(series.format.fill.fore_color.rgb), "AB3412")
        self.assertEqual(series.values, (42.0,))
        with ZipFile(output) as package:
            self.assertFalse(any(b"Private" in package.read(n) for n in package.namelist()))
            self.assertEqual(len([n for n in package.namelist() if n.endswith(".xlsx")]), 1)

    @unittest.skipUnless(shutil.which("soffice") and shutil.which("pdftotext"), "Docker integration")
    def test_render(self):
        output, _ = generate(source(), [Slide(title="Umsatz", text="Neue Daten")], footer="Team")
        report, _ = inspect_pdf(convert_to_pdf(output, "pptx"), output, "pptx")
        self.assertEqual(report["warnings"], [])
