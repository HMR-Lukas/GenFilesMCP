from io import BytesIO
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from PIL import Image
from pydantic import ValidationError
from urllib3 import HTTPResponse

from tools.docx_tool import generate_word
from utils.document_builder import build_docx_from_dict
from utils.pydantic_models_arguments import DocumentElement
from utils.web_image import WebImageError, download_web_image


URL = "https://images.example.org/photo?size=small"
PUBLIC = [(2, 1, 6, "", ("93.184.216.34", 443))]
PRIVATE = [(2, 1, 6, "", ("127.0.0.1", 443))]


def picture(fmt="PNG"):
    data = BytesIO()
    Image.new("RGB", (40, 20), "blue").save(data, fmt)
    data.seek(0)
    return data


class WebImageTests(unittest.TestCase):
    def test_exactly_one_source(self):
        element = DocumentElement(image={"url": URL})
        self.assertEqual(element.type, "Image")
        for invalid in [{}, {"url": URL, "id": "abc"}, {"url": "file:///test"}, {"id": URL}]:
            with self.subTest(invalid=invalid), self.assertRaises(ValidationError):
                DocumentElement(image=invalid)

    @patch("utils.document_builder.download_file")
    @patch("utils.web_image.socket.getaddrinfo", return_value=PUBLIC)
    @patch("utils.web_image.urllib3.HTTPSConnectionPool")
    def test_mixed_document_embeds_both_sources(self, pool, dns, upload):
        upload.return_value = picture()
        request = pool.return_value.__enter__.return_value.urlopen
        request.return_value = HTTPResponse(body=picture("JPEG"), status=200, preload_content=False)
        sections = [{"type": "Image", "url": URL, "caption": "Web photo"},
                    {"type": "Image", "id": "abc"}]
        doc = build_docx_from_dict({"sections": sections}, BytesIO(), {"headers": "Bearer test"}, "owui")
        upload.assert_called_once_with("owui", "Bearer test", "abc")
        self.assertEqual(pool.call_args.args[0], "93.184.216.34")
        self.assertEqual(request.call_args.args, ("GET", "/photo?size=small"))
        self.assertNotIn("Authorization", request.call_args.kwargs["headers"])
        with ZipFile(doc) as archive:
            self.assertEqual(len([n for n in archive.namelist() if n.startswith("word/media/")]), 2)
            self.assertNotIn(b'TargetMode="External"', archive.read("word/_rels/document.xml.rels"))
        reopened = Document(doc)
        self.assertEqual(len(reopened.inline_shapes), 2)
        self.assertIn("Web photo", [p.text for p in reopened.paragraphs])

    @patch("utils.web_image.socket.getaddrinfo", side_effect=[PUBLIC, PRIVATE])
    @patch("utils.web_image.urllib3.HTTPSConnectionPool")
    def test_private_redirect_blocked(self, pool, dns):
        pool.return_value.__enter__.return_value.urlopen.return_value = HTTPResponse(
            status=302, headers={"Location": "https://localhost/image"}, body=BytesIO(), preload_content=False)
        with self.assertRaisesRegex(WebImageError, "public Internet"):
            download_web_image(URL)
        self.assertEqual(pool.call_count, 1)

    @patch("utils.web_image._download")
    def test_formats_and_invalid_content(self, download):
        for fmt in ("WEBP", "GIF", "BMP"):
            download.return_value = picture(fmt)
            with Image.open(download_web_image(URL)) as result:
                self.assertEqual(result.format, "PNG")
        download.return_value = BytesIO(b"<html>not an image</html>")
        with self.assertRaisesRegex(WebImageError, "direct link"):
            build_docx_from_dict({"sections": [{"type": "Image", "url": URL}]}, BytesIO(), {}, "")

    @patch("utils.web_image.MAX_BYTES", 10)
    @patch("utils.web_image.socket.getaddrinfo", return_value=PUBLIC)
    @patch("utils.web_image.urllib3.HTTPSConnectionPool")
    def test_download_limit(self, pool, dns):
        pool.return_value.__enter__.return_value.urlopen.return_value = HTTPResponse(
            status=200, body=picture(), preload_content=False)
        with self.assertRaisesRegex(WebImageError, "download limit"):
            download_web_image(URL)

    def test_script_mode_preserves_source_order(self):
        with patch("tools.docx_tool.download_web_image", return_value=picture("JPEG")), \
             patch("tools.docx_tool.download_file", return_value=picture()), \
             patch("utils.office_export.get_user_id", return_value="user"), \
             patch("utils.office_export.upload_file", return_value=({"ok": True}, {})):
            script = "assert images[0].read(2) == b'\\xff\\xd8' and images[1].read(4) == b'\\x89PNG'"
            result = generate_word(script, "demo", [URL, "abc"], {}, "owui", False, "")
            self.assertEqual(result, {"ok": True})
