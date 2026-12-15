from io import BytesIO
import unittest

from docx import Document

from utils.pydantic_models_arguments import WordEdit
from utils.word_edit import edit_document
from utils.word_placeholders import fill_template
from utils.word_versions import compare_versions


def template():
    doc = Document()
    p = doc.add_paragraph('Hello {{ku')
    p.add_run('nde}}')
    doc.add_paragraph('{{items}}')
    doc.sections[0].header.paragraphs[0].text = '{{kunde}}'
    t = doc.add_table(rows=2, cols=2)
    t.cell(1, 0).text = '{{lines.name}}'
    t.cell(1, 1).paragraphs[0].add_run('{{lines.price}}').bold = True
    src = BytesIO()
    doc.save(src)
    return src


def filled_template():
    return fill_template(template(), {'kunde': 'Anna'}, {
        'items': [{'Name': 'Coffee', 'Price': '5'}],
        'lines': [{'name': 'Milk', 'price': '3'}, {'name': 'Tea', 'price': '4'}]})


class WordTemplateTests(unittest.TestCase):
    def test_inspect_split_fields(self):
        src = template()
        self.assertEqual(fill_template(src, {}, {}, True), ['items', 'kunde', 'lines.name', 'lines.price'])

    def test_reject_incomplete_record(self):
        src = template()
        with self.assertRaisesRegex(ValueError, "required fields"):
            fill_template(src, {}, {'lines': [{'name': 'Milk'}]})

    def test_fill_header_and_repeat_styled_rows(self):
        doc = Document(filled_template())
        self.assertEqual(doc.paragraphs[0].text, 'Hello Anna')
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'Anna')
        self.assertEqual(doc.tables[0].cell(0, 0).text, 'Name')
        self.assertEqual(doc.tables[1].cell(2, 1).text, '4')
        self.assertTrue(doc.tables[1].cell(2, 1).paragraphs[0].runs[0].bold)

    def test_style_cell_in_repeated_row(self):
        src = filled_template()
        edits = [WordEdit(action='format', cell={'table': 1, 'row': 1, 'column': 1},
                          cell_layout={'padding_cm': 0.1, 'vertical_alignment': 'bottom',
                                       'borders': {'top': {'style': 'double'}}})]
        result = edit_document(src, edits)
        self.assertTrue(compare_versions(src, result, edits=edits)['verified'])
        cell = Document(result).tables[1].cell(1, 1)
        self.assertEqual(cell.text, '3')
        self.assertTrue(cell._tc.xpath('./w:tcPr/w:tcBorders/w:top[@w:val="double"]'))
