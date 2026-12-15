from io import BytesIO
import unittest
from unittest.mock import patch

from requests import Timeout

from utils.download_file import download_file
from utils.upload_file import upload_file


class TransferTests(unittest.TestCase):
    @patch("utils.download_file.get", side_effect=Timeout())
    def test_download_timeout(self, get):
        result = download_file("url", "token", "id")
        self.assertIn("timed out", result["error"]["message"])
        self.assertIn("timeout", get.call_args.kwargs)

    @patch("utils.upload_file.post")
    @patch("utils.upload_file.get", side_effect=Timeout())
    def test_status_timeout(self, get, post):
        post.return_value.status_code = 200
        post.return_value.json.return_value = {"id": "test"}
        with self.assertRaisesRegex(TimeoutError, "processing status timed out"):
            upload_file("url", "token", BytesIO(), "test", "docx")
        self.assertIn("timeout", get.call_args.kwargs)
