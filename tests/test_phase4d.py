from io import BytesIO
import shutil
import subprocess
import unittest

from docx import Document
from docx.oxml.ns import qn

from utils.document_builder import build_docx_from_dict
from utils.office_export import convert_to_pdf
from utils.pydantic_models_arguments import Table, WordEdit
from utils.pydantic_models_endpoints import EditDocxRequest
from utils.word_edit import edit_document
from utils.word_placeholders import fill_template
from utils.word_review import list_blocks
from utils.word_revisions import proposed_view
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


def filled():
    return fill_template(template(), {'kunde': 'Anna'}, {
        'items': [{'Name': 'Coffee', 'Price': '5'}],
        'lines': [{'name': 'Milk', 'price': '3'}, {'name': 'Tea', 'price': '4'}]})


def changes():
    return [WordEdit(index=0, find="Anna", text="Peter"),
            WordEdit(action='insert_after', index=0, text='World'),
            WordEdit(cell={'table': 1, 'row': 2, 'column': 1}, text='99')]


class AdvancedWordTests(unittest.TestCase):
    def test_fill(self):
        src = template()
        self.assertEqual(fill_template(src, {}, {}, True), ['items', 'kunde', 'lines.name', 'lines.price'])
        with self.assertRaises(ValueError):
            fill_template(src, {}, {'lines': [{'name': 'Milk'}]})
        doc = Document(filled())
        self.assertEqual(doc.paragraphs[0].text, 'Hello Anna')
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'Anna')
        self.assertEqual(doc.tables[0].cell(0, 0).text, 'Name')
        self.assertEqual(doc.tables[1].cell(2, 1).text, '4')
        self.assertTrue(doc.tables[1].cell(2, 1).paragraphs[0].runs[0].bold)

    def test_revisions(self):
        src = filled()
        result = edit_document(src, changes(), revision_author='Tester')
        self.assertTrue(compare_versions(src, result, edits=changes(), tracked=True)['verified'])
        doc = Document(result)
        self.assertTrue(doc.settings.element.xpath('./w:trackRevisions'))
        self.assertTrue(doc.element.xpath('.//w:del[@w:author="Tester"]'))
        self.assertTrue(doc.element.xpath('.//w:pPr/w:rPr/w:ins'))
        proposed_view(doc.element)
        self.assertEqual([p.text for p in doc.paragraphs], ['Hello Peter', 'World'])
        self.assertEqual(doc.tables[1].cell(2, 1).text, '99')
        original = Document(result)
        for p in original.element.xpath('.//w:p[w:pPr/w:rPr/w:ins]'):
            p.getparent().remove(p)
        for mark in original.element.xpath('.//w:p/w:ins | .//w:p/w:del'):
            if mark.tag == qn('w:del'):
                for node in mark.xpath('.//w:delText', namespaces=mark.nsmap):
                    node.tag = qn('w:t')
                for child in list(mark):
                    mark.addprevious(child)
            mark.getparent().remove(mark)
        restored = BytesIO()
        original.save(restored)
        original = Document(restored)
        self.assertEqual([p.text for p in original.paragraphs], ['Hello Anna'])
        self.assertEqual(original.tables[1].cell(2, 1).text, '4')
        with self.assertRaises(ValueError):
            EditDocxRequest(file_id='test', file_name='a.docx', track_changes=True,
                            table_edit={'action': 'delete_row', 'table': 0, 'row': 1})

    @unittest.skipUnless(shutil.which('libreoffice') and shutil.which('pdftotext'), 'PDF tools required')
    def test_revision_pdf(self):
        result = edit_document(filled(), changes(), revision_author='Tester')
        pdf = convert_to_pdf(result, 'docx')
        text = subprocess.check_output(['pdftotext', '-', '-'], input=pdf.getvalue()).decode()
        self.assertIn('Hello Peter', text)
        self.assertNotIn('Hello Anna', text)
        self.assertIn('World', text)

    def test_cell_edit(self):
        src = filled()
        edits = [WordEdit(action='format', cell={'table': 1, 'row': 1, 'column': 1},
                          cell_layout={'padding_cm': 0.1, 'vertical_alignment': 'bottom',
                                       'borders': {'top': {'style': 'double'}}})]
        result = edit_document(src, edits)
        self.assertTrue(compare_versions(src, result, edits=edits)['verified'])
        cell = Document(result).tables[1].cell(1, 1)
        self.assertEqual(cell.text, '3')
        self.assertTrue(cell._tc.xpath('./w:tcPr/w:tcBorders/w:top[@w:val="double"]'))

    def test_sections_and_cells(self):
        region = {'row': 1, 'column': 0, 'end_row': 2}
        table = dict(table_headers=['A', 'B'], table_rows=[['Test', 'one'], ['', 'two']],
                     merge_cells=[region], cell_padding_cm=0.2)
        with self.assertRaises(ValueError):
            Table(**{**table, 'merge_cells': [region, region]})
        sample = {'layout': {'watermark': {'text': 'ENTWURF'}, 'page_numbers': True},
                  'sections': [{'text': 'First'}, {'type': 'SectionBreak', 'orientation': 'landscape'},
                               {'type': 'Table', **table}, {'type': 'SectionBreak', 'orientation': 'portrait'},
                               {'text': 'Last'}]}
        src = build_docx_from_dict(sample, BytesIO(), {}, '')
        doc = Document(src)
        self.assertEqual([s.page_width > s.page_height for s in doc.sections], [False, True, False])
        self.assertIn('ENTWURF', doc.sections[0].header._element.xml)
        self.assertTrue(doc.tables[0].cell(1, 0)._tc.xpath('./w:tcPr/w:tcMar'))
        block = next(b for b in list_blocks(doc) if b['type'] == 'table')
        continuation = block['rows'][2][0]
        self.assertTrue(continuation['read_only'])
        with self.assertRaisesRegex(ValueError, 'top cell'):
            edit_document(src, [WordEdit(cell=continuation['cell'], text='Changed')])
