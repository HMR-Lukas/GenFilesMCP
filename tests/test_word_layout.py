import shutil
import subprocess
import unittest
from io import BytesIO
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from PIL import Image, ImageChops
from pydantic import ValidationError

from tools.docx_tool import generate_word_from_template
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.pydantic_models_endpoints import DocxBodyElements
from utils.office_export import convert_to_pdf
from utils.word_pdf import prepare_word_pdf


CONTENT = [{"header": {"level": 1, "text": "Sortiment"}}, {"paragraph": {"text": "Tee"}}]


def build(elements=CONTENT, **options):
    body = DocxBodyElements(file_name="Test", document_elements=elements, **options)
    with patch("tools.docx_tool.publish_office", side_effect=lambda stream, *args: stream):
        result = generate_word_from_template(
            body.document_cover, body.columns_body, generate_word_template_body_check(body),
            body.file_name, {"headers": "Bearer test"}, "owui", False, "collection",
            layout=body.layout, include_cover=body.include_cover,
        )
    if not isinstance(result, BytesIO):
        raise ValueError(result)
    return result


def picture():
    stream = BytesIO()
    Image.new("RGB", (20, 10), "green").save(stream, "PNG")
    stream.seek(0)
    return stream


class WordLayoutTests(unittest.TestCase):
    def test_explicit_no_cover_overrides_metadata_and_logo(self):
        with patch("utils.document_builder.download_file") as fetch:
            doc = Document(build(include_cover=False, document_cover={
                "title": "Ignored", "page_break": True, "logo": {"id": "test"}}))
            fetch.assert_not_called()
        self.assertEqual(len(doc.sections), 1)
        self.assertEqual([p.text for p in doc.paragraphs], ["Sortiment", "Tee"])
        self.assertEqual(Document(build(document_cover=None)).paragraphs[0].text, "Sortiment")

    def test_cover_logo_and_body_numbering(self):
        with patch("utils.document_builder.download_file", return_value=picture()):
            doc = Document(build(include_cover=True, document_cover={
                "title": "Title", "logo": {"id": "logo", "width_cm": 3},
                "title_format": {"font_size_pt": 32, "color": "#994411"}},
                layout={"header": "Company", "footer": "Seite {page} / {pages}", "page_number_start": 3}))
        self.assertEqual(len(doc.sections), 2)
        self.assertAlmostEqual(doc.inline_shapes[0].width.cm, 3, places=2)
        self.assertEqual(doc.paragraphs[1].runs[0].font.size.pt, 32)
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, "")
        self.assertEqual(doc.sections[1].header.paragraphs[0].text, "Company")
        self.assertEqual(doc.sections[1]._sectPr.xpath("./w:pgNumType/@w:start"), ["3"])
        self.assertEqual(doc.sections[1].footer._element.xpath(".//w:instrText/text()"), [" PAGE ", " NUMPAGES "])

    def test_page_and_local_format_overrides(self):
        doc = Document(build([CONTENT[0], {"paragraph": {"text": "Test", "format": {
            "color": "AC2211", "alignment": "right", "underline": True, "font_size_pt": 15,
            "page_break_before": True}}}], layout={
                "preset": "modern", "orientation": "landscape", "margins_cm": {"left": 3, "right": 2},
                "font_name": "Arial", "heading_sizes_pt": [23], "accent_color": "#336699"}))
        page = doc.sections[0]
        self.assertEqual(page.orientation, WD_ORIENT.LANDSCAPE)
        self.assertAlmostEqual(page.page_width.cm, 29.7, places=2)
        self.assertAlmostEqual(page.left_margin.cm, 3, places=2)
        self.assertEqual(doc.styles["Normal"].font.name, "Arial")
        self.assertEqual(doc.styles["Heading 1"].font.size.pt, 23)
        self.assertEqual(str(doc.styles["Heading 1"].font.color.rgb), "336699")
        p = doc.paragraphs[1]
        self.assertTrue(p.paragraph_format.page_break_before)
        self.assertEqual(p.alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertTrue(p.runs[0].underline)
        self.assertEqual(p.runs[0].font.size.pt, 15)
        self.assertEqual(str(p.runs[0].font.color.rgb), "AC2211")

    def test_contents_bookmarks_and_pdf_copy(self):
        original = build(CONTENT + [{"header": {"level": 2, "text": "Details"}}],
                         layout={"table_of_contents": True, "toc_depth": 1, "page_numbers": True})
        doc = Document(original)
        self.assertEqual(doc.element.xpath(".//w:bookmarkStart/@w:name"), ["_GenFiles0"])
        self.assertIn(' TOC ', doc.element.xml)
        copy = Document(prepare_word_pdf(original))
        self.assertNotIn(" TOC ", copy.element.xml)
        self.assertIn("PAGEREF _GenFiles0", copy.element.xml)
        self.assertIn(" TOC ", Document(original).element.xml)

    def test_table_theme_and_overrides(self):
        table = Document(build([{"table": {
            "table_headers": ["A", "B"], "table_rows": [["x", "1"], ["y", "2"]],
            "stripe_color": "EFEFEF", "border_color": "ABCDEF",
            "cell_formats": [{"row": 1, "column": 1, "fill": "#FFAA00", "bold": True}]
        }}], layout={"accent_color": "112233"})).tables[0]
        self.assertEqual(table._tbl.xpath(".//w:shd/@w:fill"), ["112233", "112233", "FFAA00", "EFEFEF", "EFEFEF"])
        self.assertEqual(table._tbl.xpath(".//w:insideV/@w:color"), ["ABCDEF"])
        self.assertTrue(table.cell(1, 1).paragraphs[0].runs[0].bold)

    def test_reference_has_no_body_or_comments_in_output(self):
        template = Document()
        run = template.add_paragraph("Old document").runs[0]
        template.add_comment(runs=run, text="Private")
        template.sections[0].left_margin = Cm(4)
        template.styles["Normal"].font.size = Pt(13)
        template.styles["Normal"].font.name = "Carlito"
        header = template.sections[0].header.paragraphs[0]
        header.add_run("Brand").add_picture(picture(), width=Cm(1))
        source = BytesIO()
        template.save(source)
        with patch("utils.document_builder.download_file", return_value=source) as fetch:
            stream = build(layout={"template_file_id": "template"}, include_cover=True)
            fetch.assert_called_once_with("owui", "Bearer test", "template")
        doc = Document(stream)
        self.assertEqual(doc.styles["Normal"].font.name, "Carlito")
        self.assertEqual(doc.styles["Normal"].font.size.pt, 13)
        self.assertAlmostEqual(doc.sections[-1].left_margin.cm, 4, places=2)
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, "")
        self.assertEqual(doc.sections[-1].header.paragraphs[0].text, "Brand")
        with ZipFile(stream) as archive:
            self.assertNotIn("word/comments.xml", archive.namelist())
            self.assertNotIn(b"Old document", archive.read("word/document.xml"))
            self.assertTrue(any(name.startswith("word/media/") for name in archive.namelist()))

    def test_reference_layout_includes_variants_examples_columns_and_tables(self):
        template = Document()
        template.settings.odd_and_even_pages_header_footer = True
        first = template.sections[0]
        first.different_first_page_header_footer = True
        first.first_page_header.paragraphs[0].text = "Letterhead"
        first.even_page_footer.paragraphs[0].text = "Even"
        first.header.paragraphs[0].text = "Inherited"
        section = template.add_section()
        section._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
        section.gutter = Cm(1)
        template.add_heading("Heading example", 1).runs[0].font.size = Pt(25)
        template.add_paragraph("Sample").paragraph_format.left_indent = Cm(1.5)
        template.add_table(1, 1, style="Table Grid")
        source = BytesIO()
        template.save(source)
        content = CONTENT + [{"table": {"table_headers": ["Product"], "table_rows": [["Tea"]]}}]
        with patch("utils.document_builder.download_file", return_value=source):
            doc = Document(build(content, layout={"template_file_id": "ref"}))
            changed = Document(build(content, columns_body=1, layout={
                "template_file_id": "ref", "header": "Override", "heading_sizes_pt": [21]}))
        section = doc.sections[0]
        self.assertTrue(section.different_first_page_header_footer)
        self.assertTrue(doc.settings.odd_and_even_pages_header_footer)
        self.assertEqual(section.header.paragraphs[0].text, "Inherited")
        self.assertEqual(section.first_page_header.paragraphs[0].text, "Letterhead")
        self.assertEqual(section.even_page_footer.paragraphs[0].text, "Even")
        self.assertEqual(section._sectPr.xpath("./w:cols/@w:num"), ["2"])
        self.assertAlmostEqual(section.gutter.cm, 1, places=2)
        self.assertEqual(doc.styles["Heading 1"].font.size.pt, 25)
        self.assertAlmostEqual(doc.styles["Normal"].paragraph_format.left_indent.cm, 1.5, places=2)
        self.assertEqual(doc.tables[0].style.name, "Table Grid")
        self.assertEqual(changed.sections[0].first_page_header.paragraphs[0].text, "Override")
        self.assertEqual(changed.styles["Heading 1"].font.size.pt, 21)
        self.assertNotEqual(changed.sections[0]._sectPr.xpath("./w:cols/@w:num"), ["2"])

    def test_bad_layout_does_not_publish(self):
        with self.assertRaisesRegex(ValueError, "margins"):
            build(layout={"paper_size": "A5", "margins_cm": 9})
        with self.assertRaisesRegex(ValueError, "heading"):
            build([CONTENT[1]], layout={"table_of_contents": True})
        with self.assertRaises(ValidationError):
            build(layout={"accent_color": "red"})

    def test_watermark_and_orientation_changes(self):
        elements = [
            {"paragraph": {"text": "First"}},
            {"section_break": {"orientation": "landscape"}},
            {"paragraph": {"text": "Wide"}},
            {"section_break": {"orientation": "portrait"}},
            {"paragraph": {"text": "Last"}},
        ]
        doc = Document(build(elements, layout={"watermark": {"text": "ENTWURF"}, "page_numbers": True}))
        self.assertEqual([s.page_width > s.page_height for s in doc.sections], [False, True, False])
        self.assertIn("ENTWURF", doc.sections[0].header._element.xml)

class TextImageTests(unittest.TestCase):
    def render(self, side="right"):
        block = {"text": "**Coffee** beans.\nSecond paragraph.", "image_side": side,
                 "image": {"id": "photo", "caption": "Photo"}}
        with patch("utils.document_builder.download_file", return_value=picture()):
            return build([{"text_image": block}, {"paragraph": {"text": "Below"}}])

    def test_editable_row_and_caption_on_either_side(self):
        for side, index in (("right", 1), ("left", 0)):
            with self.subTest(side=side):
                doc = Document(self.render(side))
                table = doc.tables[0]
                self.assertFalse(table.autofit)
                self.assertTrue(table._tbl.xpath('./w:tblPr/w:tblBorders/w:insideV[@w:val="nil"]'))
                cells = table.rows[0].cells
                self.assertTrue(cells[index]._tc.xpath(".//w:drawing"))
                self.assertEqual(cells[index].paragraphs[-1].text, "Photo")
                self.assertTrue(cells[1-index].paragraphs[0].runs[0].bold)
                self.assertEqual(cells[1-index].paragraphs[1].text, "Second paragraph.")
                self.assertEqual(doc.paragraphs[-1].text, "Below")
                self.assertLessEqual(doc.inline_shapes[0].width, cells[index].width)

    def test_side_images_share_the_document_limit(self):
        block = {"text_image": {"text": "Coffee", "image": {"url": "https://example.org/a.png"}}}
        with self.assertRaisesRegex(ValidationError, "24 inline images"):
            DocxBodyElements(file_name="Test", document_elements=[block] * 24 + [{"image": {"id": "last"}}])

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftoppm"), "PDF tools required")
    def test_pdf_picture_is_right_of_text_at_same_height(self):
        pdf = convert_to_pdf(self.render(), "docx")
        png = subprocess.check_output(["pdftoppm", "-singlefile", "-scale-to", "600", "-png", "-"],
                                      input=pdf.getvalue())
        page = Image.open(BytesIO(png)).convert("RGB")
        # The solid green fixture and the first line must overlap vertically.
        green = ImageChops.subtract(page.getchannel("G"), page.getchannel("R"))
        bounds = green.point(lambda x: 255 if x > 80 else 0).getbbox()
        self.assertIsNotNone(bounds)
        left, top, _, bottom = bounds
        self.assertGreater(left, page.width // 2)
        self.assertLess(page.crop((0, top, page.width // 2, bottom)).convert("L").getextrema()[0], 150)
