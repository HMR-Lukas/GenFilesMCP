"""Bound expensive tool calls and verify the caller before any tool runs."""
import asyncio
from contextvars import ContextVar
import json
from threading import BoundedSemaphore

from fastmcp.exceptions import ToolError
from fastmcp.server.middleware import Middleware

from utils.authorization import _get_bearer_token
from utils.get_user_id import get_user_id

current_owner = ContextVar("current_owner", default=None)
MAX_ARGUMENT_BYTES = 2 * 1024 * 1024


class RequestGuard(Middleware):
    def __init__(self, url, build_context):
        self.url = url
        self.build_context = build_context
        self.slots = BoundedSemaphore(4)

    async def on_call_tool(self, context, call_next):
        token = _get_bearer_token(self.build_context())
        if not token or not token.lower().startswith("bearer ") or not token[7:].strip():
            raise ToolError("A valid Open WebUI session token is required.")
        if not self.slots.acquire(blocking=False):
            raise ToolError("Server busy. Retry this request later.")
        try:
            if len(json.dumps(context.message.arguments, ensure_ascii=False).encode()) > MAX_ARGUMENT_BYTES:
                raise ToolError("Tool arguments exceed 2 MiB.")
            owner = await asyncio.to_thread(get_user_id, self.url, token)
            if not isinstance(owner, str) or not owner.strip():
                raise ToolError("Open WebUI could not verify your session.")
            reset = current_owner.set(owner)
            try:
                return await call_next(context)
            finally:
                current_owner.reset(reset)
        finally:
            self.slots.release()
