from io import BytesIO
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from docx import Document

from utils import design_library as library
from utils.document_builder import build_docx_from_dict
from utils.word_design import WordLayout


class LibraryTests(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(TemporaryDirectory()))
        self.shared = root / "shared"
        (self.shared / "templates").mkdir(parents=True)
        self.enterContext(patch.object(library, "SHARED", self.shared))
        self.enterContext(patch.object(library, "PERSONAL", root / "personal"))
        self.uid = self.enterContext(patch.object(library, "get_user_id", return_value="one"))
        self.request = {"headers": {"authorization": "Bearer user"}}

    def upload(self, name, data):
        with patch.object(library, "_fetch", return_value=data):
            return library.save_asset(self.request, "webui", "file-1", name)

    def test_shared_json_overrides_only_explicit_settings(self):
        (self.shared / "templates" / "Brand.json").write_text(
            '{"preset":"modern","page_numbers":true,"font_name":"Example"}')
        options = WordLayout(template_name="Brand.json", page_numbers=False)
        design, source = library.load_design(options, {}, "")
        self.assertIsNone(source)
        self.assertFalse(design.page_numbers)
        self.assertEqual(design.font_name, "Example")
        self.assertEqual(design.accent_color, "006A69")
        self.assertFalse(design.uses_template)

    def test_docx_reuse_is_scoped_and_skips_body(self):
        template = Document()
        template.add_paragraph("Omit me")
        template.sections[0].header.paragraphs[0].text = "Company"
        data = BytesIO()
        template.save(data)
        self.upload("Brand.docx", data.getvalue())
        options = {"template_name": "Brand.docx"}
        doc = Document(build_docx_from_dict({"layout": options}, BytesIO(), self.request, "webui"))
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, "Company")
        self.assertNotIn("Omit me", [p.text for p in doc.paragraphs])
        self.uid.return_value = "two"
        with self.assertRaisesRegex(ValueError, "Unknown template"):
            library.load_design(options, self.request, "webui")

    def test_reject_invalid_or_ambiguous_inputs(self):
        for name, data in [("../a.json", b"{}"), ("a.ttf", b"invalid"), ("a.docx", b"text"),
                           ("a.json", b'{"template_file_id":"other"}'), ("a.exe", b"")]:
            with self.subTest(name=name), self.assertRaises(ValueError):
                self.upload(name, data)
        with self.assertRaises(ValueError):
            library.load_design(dict(template_name="abc.json", template_file_id="z"), {}, "")
        with self.assertRaises(ValueError):
            library.save_asset({"headers": "Bearer server"}, "", google_font="Inter")
        with self.assertRaises(ValueError):
            library.save_asset(self.request, "", google_font="https://invalid.example")

    def test_template_scopes(self):
        (self.shared / "templates" / "Brand.json").write_bytes(b"{}")
        self.upload("Brand.json", b"{}")
        self.upload("Private.json", b"{}")
        result = library.list_assets("one")
        self.assertEqual(result["shared_templates"], ["Brand.json"])
        self.assertEqual([item["name"] for item in result["personal"]["files"]], ["Brand.json", "Private.json"])

    def test_excel_design_scopes_and_validation(self):
        from utils.excel_design import ExcelLayout
        layout = ExcelLayout(template_name="Brand.excel.json", auto_filter=False)
        (self.shared / "templates" / layout.template_name).write_bytes(b'{"preset":"modern"}')
        self.upload(layout.template_name, b'{"preset":"finance","auto_filter":true}')
        style = library.load_excel_design(layout, self.request, "webui")
        self.assertEqual(style.preset, "finance")
        self.assertFalse(style.auto_filter)
        self.uid.return_value = "two"
        self.assertEqual(library.load_excel_design(layout, self.request, "webui").preset, "modern")
        with self.assertRaises(ValueError):
            self.upload("Bad.excel.json", b'{"template_name":"Brand.excel.json"}')
        with self.assertRaises(ValueError):
            library.load_design(WordLayout(template_name=layout.template_name), self.request, "webui")

    def test_repeat_upload_does_not_replace_a_design(self):
        self.upload("a.json", b"{}")
        self.upload("a.json", b"{}")
        with self.assertRaisesRegex(ValueError, "already used"):
            self.upload("a.json", b'{"page_numbers":true}')

    @unittest.skipUnless(shutil.which("ots-sanitize"), "OpenType Sanitizer required")
    def test_bad_font_never_reaches_fontconfig(self):
        with self.assertRaisesRegex(ValueError, "OpenType validation"):
            self.upload("broken.ttf", b"\x00\x01\x00\x00invalid")
        self.assertFalse((library.personal_root("one") / "fonts" / "broken.ttf").exists())

    @unittest.skipUnless(shutil.which("fc-match") and shutil.which("ots-sanitize"), "Font tools required")
    def test_font_upload_uses_internal_family_and_separate_configs(self):
        path = subprocess.check_output(["fc-match", "--format=%{file}", "Carlito"]).decode()
        family = subprocess.check_output(["fc-match", "--format=%{family[0]}", "Carlito"]).decode()
        result = self.upload("MyFont.ttf", Path(path).read_bytes())
        self.assertEqual(self.upload("MyFont.ttf", Path(path).read_bytes()), result)
        self.assertEqual(result["font_families"], [family])
        for owner in ("one", "two"):
            env = library.font_environment(self.shared, owner)
            config = Path(env["FONTCONFIG_FILE"]).read_text()
            self.assertEqual(str(library.personal_root("one")) in config, owner == "one")
