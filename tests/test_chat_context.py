import unittest
from unittest.mock import patch

import requests

from tools.chat_context import get_chat_context


URL = "http://open-webui:8080"
CHAT = "31a2834c-44ed-4730-9f98-2eb93f7a10ee"
HEADERS = {"Authorization": "Bearer test", "X-OpenWebUI-Chat-Id": CHAT}


@patch("tools.chat_context.requests.get")
class ChatContextTests(unittest.TestCase):
    def test_only_active_branch_and_upload_metadata(self, get):
        doc = {"id": "doc", "name": "report.docx", "content": "private"}
        image = {"type": "image", "name": "photo.png", "url": "/api/v1/files/pic/content"}
        other = {"id": "other", "name": "other.docx"}
        messages = {
            "root": {"role": "user", "files": [doc]},
            "other": {"role": "user", "files": [other], "parentId": "root"},
            "active": {"role": "user", "files": [image, doc], "parentId": "root"},
            "answer": {"role": "assistant", "files": [other], "parentId": "active"},
        }
        get.return_value.status_code = 200
        get.return_value.json.return_value = {
            "chat": {"history": {"messages": messages, "currentId": "answer"}}
        }
        result = get_chat_context(URL, HEADERS)
        get.assert_called_once_with(f"{URL}/api/v1/chats/{CHAT}",
                                    headers={"Authorization": "Bearer test"},
                                    timeout=10, allow_redirects=False)
        self.assertEqual(result, {
            "files": [{"id": "doc", "name": "report.docx"}],
            "attached_images": [{"img_id": "pic", "file_name": "photo.png"}],
        })

    def test_flat_messages(self, get):
        get.return_value.status_code = 200
        get.return_value.json.return_value = {"chat": {"messages": [
            {"role": "user", "files": [{"id": "old", "name": "old.docx"}]},
            {"role": "user", "files": [
                {"file": {"id": "pic", "filename": "img.jpg", "meta": {"content_type": "image/jpeg"}}},
                {"id": "new", "name": "new.docx"}, {"type": "collection", "id": "skip"},
            ]},
        ]}}
        result = get_chat_context(URL, HEADERS)
        self.assertEqual([f["id"] for f in result["files"]], ["new", "old"])
        self.assertEqual(result["attached_images"], [{"img_id": "pic", "file_name": "img.jpg"}])

    def test_missing_session_or_invalid_chat_never_queries_webui(self, get):
        for headers in [{}, {"X-OpenWebUI-Chat-Id": CHAT}, {"Authorization": "Bearer test"},
                        {**HEADERS, "X-OpenWebUI-Chat-Id": "{{CHAT_ID}}"},
                        {**HEADERS, "X-OpenWebUI-Chat-Id": "../files"}]:
            self.assertIn("error", get_chat_context(URL, headers))
        get.assert_not_called()

    def test_failure_does_not_expose_server_response(self, get):
        get.return_value.status_code = 403
        get.return_value.text = "private"
        result = get_chat_context(URL, HEADERS)
        self.assertIn("403", result["error"])
        self.assertNotIn("private", result["error"])
        get.side_effect = requests.Timeout()
        self.assertIn("error", get_chat_context(URL, HEADERS))
