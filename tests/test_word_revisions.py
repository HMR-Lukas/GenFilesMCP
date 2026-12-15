from io import BytesIO
import shutil
import subprocess
import unittest

from docx import Document
from docx.oxml.ns import qn

from utils.office_export import convert_to_pdf
from utils.pydantic_models_arguments import WordEdit
from utils.pydantic_models_endpoints import EditDocxRequest
from utils.word_edit import edit_document
from utils.word_revisions import proposed_view
from utils.word_versions import compare_versions


def source_document():
    doc = Document()
    doc.add_paragraph("Hello Anna")
    table = doc.add_table(rows=3, cols=2)
    table.cell(2, 1).text = "4"
    stream = BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream


def changes():
    return [WordEdit(index=0, find="Anna", text="Peter"),
            WordEdit(action='insert_after', index=0, text='World'),
            WordEdit(cell={'table': 0, 'row': 2, 'column': 1}, text='99')]


class WordRevisionTests(unittest.TestCase):
    def test_proposed_text_and_revision_metadata(self):
        src = source_document()
        result = edit_document(src, changes(), revision_author='Tester')
        self.assertTrue(compare_versions(src, result, edits=changes(), tracked=True)['verified'])
        doc = Document(result)
        self.assertTrue(doc.settings.element.xpath('./w:trackRevisions'))
        self.assertTrue(doc.element.xpath('.//w:del[@w:author="Tester"]'))
        self.assertTrue(doc.element.xpath('.//w:pPr/w:rPr/w:ins'))
        proposed_view(doc.element)
        self.assertEqual([p.text for p in doc.paragraphs], ['Hello Peter', 'World'])
        self.assertEqual(doc.tables[0].cell(2, 1).text, '99')

    def test_rejecting_revisions_restores_original_text(self):
        result = edit_document(source_document(), changes(), revision_author='Tester')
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
        self.assertEqual(original.tables[0].cell(2, 1).text, '4')

    def test_reject_tracking_structural_edits(self):
        with self.assertRaisesRegex(ValueError, "Track Changes"):
            EditDocxRequest(file_id='test', file_name='a.docx', track_changes=True,
                            table_edit={'action': 'delete_row', 'table': 0, 'row': 1})

    @unittest.skipUnless(shutil.which('libreoffice') and shutil.which('pdftotext'), 'PDF tools required')
    def test_pdf_shows_proposed_text(self):
        result = edit_document(source_document(), changes(), revision_author='Tester')
        pdf = convert_to_pdf(result, 'docx')
        text = subprocess.check_output(['pdftotext', '-', '-'], input=pdf.getvalue()).decode()
        self.assertIn('Hello Peter', text)
        self.assertNotIn('Hello Anna', text)
        self.assertIn('World', text)
