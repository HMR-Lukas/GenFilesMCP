from io import BytesIO
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm
from docx.oxml.ns import qn
from pydantic import ValidationError

from utils.document_builder import build_docx_from_dict
from utils.generate_word_template_body_check import generate_word_template_body_check
from utils.pydantic_models_arguments import DocumentElement, Table, WordEdit
from utils.pydantic_models_endpoints import DocxBodyElements
from utils.word_edit import edit_document
from utils.word_review import list_blocks


DATA = dict(table_headers=["Artikel", "Beschreibung", "Preis"],
            table_rows=[["Tee", "Grüner Tee aus Japan", "4,90 €"],
                        ["Kaffee", "Ganze Bohnen", "8,50 €"]])


def build(*layouts, columns=1):
    body = DocxBodyElements(
        document_cover=dict(title="Sortiment", subtitle="", description="", author="",
                            month="", year="", page_break=False),
        columns_body=columns, file_name="Tabellen",
        document_elements=[dict(type="Table", table={**DATA, **layout}) for layout in layouts],
    )
    sections = generate_word_template_body_check(body)
    return build_docx_from_dict(dict(metadata=body.document_cover.model_dump(),
                                     sections=sections, columns_body=columns), BytesIO(), {}, "")


class TableTests(unittest.TestCase):
    def test_missing_table_types_in_mixed_document(self):
        table = {**DATA, "column_weights": [1, 3, 1], "table_rows": DATA["table_rows"] * 5}
        header = dict(type="ParagraphHeader", header=dict(level=1, text="Sortiment"))
        paragraph = dict(type="ParagraphBody", paragraph=dict(text="Kaffeesorten"))
        body = DocxBodyElements(
            document_cover=dict(title="Sortiment", subtitle="", description="", author="",
                                month="", year="", page_break=True),
            columns_body=1, file_name="Kaffee",
            document_elements=[
                header, paragraph, header,
                {"table": {**table, "style": "Table Grid", "row_heights_cm": [None] * 11}},
                paragraph, header,
                {"table": {**table, "style": "Light Shading Accent 1",
                           "row_heights_cm": [1.2, 1, 1.5, 1.1, 1, 1.4, .9, 1.5, 1.2, 1, 1.3]}},
            ],
        )
        sections = generate_word_template_body_check(body)
        self.assertEqual([sections[i]["type"] for i in (3, 6)], ["Table", "Table"])
        doc = Document(build_docx_from_dict(
            dict(metadata=body.document_cover.model_dump(), sections=sections), BytesIO(), {}, ""
        ))
        self.assertEqual([len(t.rows) for t in doc.tables], [11, 11])
        self.assertEqual([t.style.name for t in doc.tables], ["Table Grid", "Light Shading Accent 1"])

    def test_invalid_element_types(self):
        for element in [{}, {"table": DATA, "paragraph": {"text": "Test"}},
                        {"type": "Image", "table": DATA}, {"type": "Unknown", "table": DATA}]:
            with self.subTest(element=element), self.assertRaises(ValidationError):
                DocumentElement.model_validate(element)

    def test_legacy(self):
        table = Document(build(dict(caption="Preise"))).tables[0]
        self.assertTrue(table.autofit)
        self.assertEqual(table.style.name, "Light List Accent 1")
        for row in table.rows:
            self.assertTrue(row._tr.xpath("./w:trPr/w:cantSplit"))
        split = Document(build(dict(allow_row_split=True))).tables[0]
        self.assertFalse(split._tbl.xpath(".//w:cantSplit"))
        self.assertEqual(table.cell(1, 1).text, DATA["table_rows"][0][1])

    def test_weights_and_format(self):
        for columns in (1, 2):
            doc = Document(build(dict(column_weights=[1, 3, 1], repeat_header=True,
                                      column_alignments=["left", "center", "right"],
                                      row_heights_cm=[1, None, 2], style="Table Grid"), columns=columns))
            table = doc.tables[0]
            if columns == 2:
                sections = doc.sections[-1]._sectPr.findall(qn("w:cols"))
                self.assertEqual([s.get(qn("w:num")) for s in sections], ["2"])
            self.assertFalse(table.autofit)
            self.assertEqual(table.style.name, "Table Grid")
            self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
            self.assertAlmostEqual(table.rows[0].height.cm, 1, places=2)
            self.assertIsNone(table.rows[1].height)
            self.assertEqual(table.cell(1, 2).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
            self.assertAlmostEqual(table.columns[1].width.cm, (15.24 if columns == 1 else 6.985) * .6, places=2)

    def test_shared_grid(self):
        table = Document(build(dict(column_widths_cm=[3, 8, 3],
                                    cell_widths_cm=[None, [4, 7, 3], None]))).tables[0]
        self.assertEqual(len(table.columns), 4)
        self.assertEqual(table.rows[1].cells[0].width.twips, Cm(4).twips)
        self.assertEqual(table.rows[1]._tr.tc_lst[0].grid_span, 2)

    def test_invalid_layout(self):
        for options in [dict(table_rows=[["one"]]), dict(column_weights=[1, 0, 1]),
                        dict(column_widths_cm=[2]), dict(row_heights_cm=[1]),
                        dict(column_weights=[1]*3, column_widths_cm=[2]*3),
                        dict(cell_widths_cm=[[1]*3, [2]*3, [1]*3])]:
            with self.subTest(options=options), self.assertRaises(ValidationError):
                Table.model_validate({**DATA, **options})

    def test_overlapping_merges_are_invalid(self):
        region = {"row": 1, "column": 0, "end_row": 2}
        with self.assertRaises(ValidationError):
            Table(**DATA, merge_cells=[region, region])

    def test_vertical_merge_continuation_is_read_only(self):
        src = build({"merge_cells": [{"row": 1, "column": 0, "end_row": 2}], "cell_padding_cm": 0.2})
        doc = Document(src)
        self.assertTrue(doc.tables[0].cell(1, 0)._tc.xpath('./w:tcPr/w:tcMar'))
        block = next(b for b in list_blocks(doc) if b['type'] == 'table')
        continuation = block['rows'][2][0]
        self.assertTrue(continuation['read_only'])
        with self.assertRaisesRegex(ValueError, 'top cell'):
            edit_document(src, [WordEdit(cell=continuation['cell'], text='Changed')])
