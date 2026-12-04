"""exchangelib's item.mime_content on Graph, for reading.

- A saved message: GET {mailbox}/messages/{id}/$value (Mail.Read) on first access. The bytes are kept
  until the item's id or changekey changes.
- A message read from an ItemAttachment: GET .../attachments/{id}/$value, the attached message's MIME.
- An unsaved message: None, as in exchangelib.

Graph cannot select the MIME in a list (no $select for it): .only("mime_content") is taken and selects
nothing, the MIME comes with one GET per message on first access; filtering or sorting on it raises
UnsupportedField (spec/fields/message.json).
Creating a message from MIME is not supported: assigning mime_content raises UnsupportedFeature.
Events have no MIME in Graph (GET /events/{id}/$value: HTTP 405, checked on a tenant 12.11.2026),
so CalendarItem has no mime_content.
"""

from __future__ import annotations

from .. import _download
from .._ids import path_id
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, EwsGraphError, UnsupportedFeature
from ._permissions import missing_permission

_CACHE = "_mime_cache"


class MimeContentMixin:
    _READ_ON_ACCESS = {"mime_content": ()}  # read on first access (GET .../$value): only() takes it
    @property
    def mime_content(self) -> bytes | None:
        """The message as MIME bytes, read from Graph on first access (None for an unsaved one)."""
        attachment = getattr(self, "_attached_to", None)
        key = ("attachment", attachment) if attachment is not None else (self.id, self.changekey)
        cached = self.__dict__.get(_CACHE)
        if cached is not None and cached[0] == key:
            return cached[1]
        if attachment is not None:
            content = attachment._mime()
        elif self.id:
            content = self._fetch_mime()
        else:
            return None
        self.__dict__[_CACHE] = (key, content)
        return content

    @mime_content.setter
    def mime_content(self, value: object) -> None:
        raise UnsupportedFeature(
            "Setting mime_content is not supported: ewsgraph reads a message's MIME but does not "
            "create messages from MIME yet.",
            reason="Graph creates a draft from MIME (POST /messages with base64 text/plain) only as a "
            "draft, so exchangelib's import into a folder has no direct equivalent.",
            replacement="Message(subject=..., body=..., attachments=[...]).save()",
        )

    def _fetch_mime(self) -> bytes:
        account = self.account
        if account is None:
            raise ValueError(f"{type(self).__name__} must have an account to read its MIME content")
        path = f"{account.mailbox_path}/messages/{path_id(self.id)}/$value"
        request = GraphRequest("GET", path, mailbox=account.primary_smtp_address)
        try:
            response = _download.fetch(lambda: account.transport.send(request), "the MIME of a message")
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, "Mail.Read", account) from exc
        if response.json is not None:
            raise EwsGraphError(f"Graph returned JSON, not MIME, for message {self.id}")
        return bytes(response.content or b"")
