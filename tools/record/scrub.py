"""Conservative, deterministic sanitizing for Graph response fixtures.

Unrecognized text is discarded. The mapping exists only in memory for one recording run.
"""
from __future__ import annotations

import re
from typing import Any
from urllib.parse import unquote, urlsplit, urlunsplit

from ewsgraph._redaction import redact_url_queries

EMAIL = re.compile(r"[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9.-]+\.[A-Z]{2,}", re.I)
GUID = re.compile(r"\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b", re.I)
FAKE_GUID = "00000000-0000-0000-0000-000000000000"
FAKE_EMAIL = re.compile(r"(?:user|msg)\d+@example\.com", re.I)
SAFE_TEXT_KEYS = {"code", "contentType", "@odata.type", "importance", "inferenceClassification",
                  "bodyType", "type", "meetingMessageType", "flagStatus", "response"}
ID_KEYS = {"id", "changekey", "parentfolderid", "conversationid", "conversationindex",
           "immutableid", "request-id", "client-request-id", "requestid", "clientrequestid"}
PATH_WORDS = {"v1.0", "beta", "users", "me", "mailFolders", "inbox", "messages", "attachments",
              "sentitems", "drafts", "deleteditems", "calendar", "events", "$value"}


def assert_clean(value: Any) -> None:
    """Reject non-placeholder addresses and GUIDs, including percent-encoded values and keys."""
    if isinstance(value, dict):
        for key, child in value.items():
            assert_clean(key)
            assert_clean(child)
    elif isinstance(value, (list, tuple)):
        for child in value:
            assert_clean(child)
    elif isinstance(value, str):
        decoded = value
        for _ in range(3):
            decoded = unquote(decoded)
        decoded = FAKE_EMAIL.sub("", decoded).replace(FAKE_GUID, "")
        if EMAIL.search(decoded) or GUID.search(decoded):
            raise ValueError("unscrubbed address or GUID in recording")


class Scrubber:
    def __init__(self) -> None:
        self._emails: dict[str, str] = {}
        self._names: dict[str, str] = {}
        self._ids: dict[str, str] = {}
        self._messages: dict[str, str] = {}

    @staticmethod
    def _mapped(mapping: dict[str, str], value: str, template: str) -> str:
        if value not in mapping:
            mapping[value] = template.format(len(mapping) + 1)
        return mapping[value]

    def _id(self, value: str) -> str:
        if GUID.fullmatch(value):
            return FAKE_GUID
        if value not in self._ids:
            # Keep length and the common Graph ID alphabet without retaining original bytes.
            token = f"fake{len(self._ids) + 1}"
            self._ids[value] = (token + "x" * max(0, len(value) - len(token)))[:max(len(value), len(token))]
        return self._ids[value]

    def _path(self, value: str) -> str:
        parts = urlsplit(value)
        segments = []
        for segment in parts.path.split("/"):
            raw = unquote(segment)
            if not raw or raw in PATH_WORDS:
                segments.append(raw)
            elif EMAIL.fullmatch(raw):
                segments.append(self._mapped(self._emails, raw.lower(), "user{}@example.com"))
            else:
                segments.append(self._id(raw))
        # Use the shared URL redactor, dropping query values in full, including paging tokens.
        path = urlunsplit((parts.scheme, parts.netloc if parts.netloc == "graph.microsoft.com" else
                           ("graph.microsoft.com" if parts.netloc else ""), "/".join(segments),
                           parts.query, ""))
        if parts.query:
            if parts.scheme:
                path = redact_url_queries(path)
            else:
                path = path.split("?", 1)[0] + "?<redacted>"
        return path

    def scrub(self, value: Any, key: str = "") -> Any:
        if isinstance(value, dict):
            result = {self._key(str(k)): self.scrub(v, str(k)) for k, v in value.items()}
        elif isinstance(value, list):
            result = [self.scrub(v, key) for v in value]
        elif not isinstance(value, str):
            result = value
        else:
            lower = key.lower()
            if lower in {"path", "@odata.nextlink", "@odata.id", "@odata.context", "webLink".lower()}:
                result = self._path(value)
            elif lower == "internetmessageid":
                result = self._mapped(self._messages, value, "<msg{}@example.com>")
            elif lower in {"address", "email", "mail", "userprincipalname"} and EMAIL.fullmatch(value):
                result = self._mapped(self._emails, value.lower(), "user{}@example.com")
            elif lower in {"name", "displayname"}:
                result = self._mapped(self._names, value, "User {}")
            elif lower in ID_KEYS or lower.endswith("id") or lower.endswith("key"):
                result = self._id(value)
            elif key in SAFE_TEXT_KEYS and re.fullmatch(r"[A-Za-z0-9.#_/-]{1,100}", value):
                result = value
            elif lower == "method" and value in {"GET", "POST", "PATCH", "DELETE"}:
                result = value
            elif lower.endswith("datetime") and re.fullmatch(r"\d{4}-\d\d-\d\dT[\d:.+-]+Z?", value):
                result = value
            else:
                result = "<redacted>"
        assert_clean(result)
        return result

    def _key(self, key: str) -> str:
        if EMAIL.search(unquote(key)) or GUID.search(unquote(key)):
            return "<redacted-key>"
        return key
