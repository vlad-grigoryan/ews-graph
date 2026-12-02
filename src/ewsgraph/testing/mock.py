"""MockTransport: records GraphRequests and replays queued responses. No network, no retries.

To test retries/limits at the HTTP level, stream C2 uses httpx.MockTransport instead.
"""

from __future__ import annotations

from collections import deque
from typing import Any

from ..contracts import BaseTransport, GraphRequest, GraphResponse
from ..errors import from_response
from ..spec_data import load_json


class MockTransport(BaseTransport):
    def __init__(self) -> None:
        self.requests: list[GraphRequest] = []
        self._queue: deque[GraphResponse | BaseException] = deque()

    def add(self, json: Any = None, *, status: int = 200, headers: dict[str, str] | None = None):
        self._queue.append(GraphResponse(status=status, headers=headers or {}, json=json))
        return self

    def add_spec_response(self, relpath: str, *, status: int = 200):
        """Queue a recorded response from spec/, e.g. "responses/inbox_page1.json"."""
        return self.add(load_json(relpath), status=status)

    def add_error(self, exc: BaseException):
        self._queue.append(exc)
        return self

    @property
    def pending(self) -> int:
        return len(self._queue)

    def send(self, request: GraphRequest) -> GraphResponse:
        self.requests.append(request)
        if not self._queue:
            raise AssertionError(f"MockTransport: no response queued for {request.method} {request.path}")
        item = self._queue.popleft()
        if isinstance(item, BaseException):
            raise item
        if not 200 <= item.status < 300:
            raise from_response(item.status, item.headers, item.json)
        return item
