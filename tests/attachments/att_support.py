"""Helpers for the attachment tests (stream D4). Offline: MockTransport only."""

from __future__ import annotations

from ewsgraph.contracts import GraphResponse
from ewsgraph.items import Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

BASE = f"/users/{MAILBOX}/messages/MSG1/attachments"
UPLOAD_URL = (
    "https://outlook.office.com/api/v2.0/Users('u')/Messages('MSG1')/AttachmentSessions('S1')"
    "?authtoken=secret-token"
)
UPLOAD_URL_2 = UPLOAD_URL.replace("S1", "S2")


class Mock(MockTransport):
    """MockTransport that can also answer raw bytes (GET .../$value)."""

    def add_content(self, content: bytes, *, status: int = 200, headers: dict | None = None):
        self._queue.append(GraphResponse(status=status, headers=headers or {}, json=None, content=content))
        return self

    def session(self, url: str = UPLOAD_URL):
        return self.add({"uploadUrl": url, "expirationDateTime": "2026-11-08T12:00:00Z",
                         "nextExpectedRanges": ["0-"]}, status=201)

    def accepted(self, next_start: int):
        return self.add({"expirationDateTime": "2026-11-08T12:00:00Z",
                         "nextExpectedRanges": [str(next_start)]})

    def created(self, attachment_id: str = "ATT1"):
        return self.add(None, status=201, headers=location(attachment_id))


def location(attachment_id: str) -> dict[str, str]:
    return {
        "Location": "https://outlook.office.com/api/v2.0/Users('u')/Messages('MSG1')"
        f"/Attachments('{attachment_id}')"
    }


def data(n: int) -> bytes:
    """n deterministic bytes whose period (251, prime) never divides a chunk boundary."""
    return (bytes(range(251)) * (n // 251 + 1))[:n]


def saved(transport: MockTransport, item_id: str = "MSG1") -> Message:
    return Message(account=make_account(transport), id=item_id)


def unsaved(transport: MockTransport) -> Message:
    return Message(account=make_account(transport))


def file_json(attachment_id: str, name: str, **extra):
    return {"@odata.type": "#microsoft.graph.fileAttachment", "id": attachment_id, "name": name,
            "contentType": "application/pdf", "size": 2048, "isInline": False,
            "lastModifiedDateTime": "2026-11-08T10:00:00Z", **extra}
