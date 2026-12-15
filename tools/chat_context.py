"""Resolve user uploads in the active branch of a saved Open WebUI chat."""

import re
from uuid import UUID

import requests


def _user_messages(chat):
    history = chat.get("history") or {}
    messages = history.get("messages") or {}
    current = history.get("currentId")
    if not messages or not current:
        for message in reversed(chat.get("messages") or []):
            if message.get("role") == "user":
                yield message
        return

    visited = set()
    while current in messages and current not in visited:
        visited.add(current)
        message = messages[current]
        if message.get("role") == "user":
            yield message
        current = message.get("parentId")


def _attachments(chat):
    files, images = [], []
    seen = set()
    for message in _user_messages(chat):
        for item in message.get("files") or []:
            if not isinstance(item, dict) or item.get("type") in ("collection", "folder", "knowledge"):
                continue
            file = item.get("file") or {}
            meta = file.get("meta") or {}
            file_id = file.get("id") or item.get("id")
            if not file_id:
                # Some image attachments only carry a local content URL.
                match = re.fullmatch(r"/api/v1/files/([\w-]+)/content(?:\?.*)?", item.get("url") or "")
                file_id = match.group(1) if match else None
            if not isinstance(file_id, str) or not re.fullmatch(r"[\w-]+", file_id) or file_id in seen:
                continue
            seen.add(file_id)
            name = item.get("name") or file.get("filename") or meta.get("name") or file_id
            mime = item.get("content_type") or meta.get("content_type") or ""
            if item.get("type") == "image" or mime.startswith("image/"):
                images.append({"img_id": file_id, "file_name": name})
            else:
                files.append({"id": file_id, "name": name})
    return {"files": files, "attached_images": images}


def get_chat_context(url, headers):
    headers = {key.lower(): value for key, value in headers.items()}
    token = headers.get("authorization", "")
    if not token.lower().startswith("bearer ") or not token[7:].strip():
        return {"error": "Select Session Token authentication for the Open WebUI MCP connection."}
    try:
        chat_id = UUID(headers.get("x-openwebui-chat-id", ""))
    except ValueError:
        return {"error": "Use a saved chat and set X-OpenWebUI-Chat-Id to {{CHAT_ID}} in the MCP connection."}

    try:
        response = requests.get(
            f"{url.rstrip('/')}/api/v1/chats/{chat_id}",
            headers={"Authorization": token},
            timeout=10,
            allow_redirects=False,
        )
        if response.status_code != 200:
            return {"error": f"Open WebUI could not read this chat (HTTP {response.status_code})."}
        chat = response.json().get("chat")
        if isinstance(chat, dict):
            return _attachments(chat)
    except requests.RequestException:
        return {"error": "Could not retrieve the chat from Open WebUI."}
    return {"error": "Open WebUI returned an invalid chat."}
