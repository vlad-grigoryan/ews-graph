"""Item and folder ids in exchangelib's form, and back to Graph's.

Graph's ids of messages, events (occurrences too), contacts, mail folders, contact folders and
attachments are EWS's ids with another base64 alphabet: Graph writes "-" for EWS's "/" and "_" for
"+" (checked on the test tenant, 15.11.2026: every message, event, occurrence, contact, folder and
attachment compared). ewsgraph gives them in EWS's form, as exchangelib does, so ids a program stored
from exchangelib keep matching; whatever goes to Graph is turned back. Both forms are accepted
everywhere: the two alphabets never share these characters, so each conversion is safe to repeat.

Two exceptions, also checked on the tenant:
- an event's changekey: Graph drops the 8 bytes EWS starts it with (the type 0x0F and the length);
  ewsgraph puts them back. Messages and contacts have the same changekey in both;
- a calendar's id is another kind of id in EWS and cannot be computed: calendars keep Graph's ids.
"""

from __future__ import annotations

import base64
import binascii
import struct
from typing import Any
from urllib.parse import quote

_TO_EWS = str.maketrans("-_", "/+")
_TO_GRAPH = str.maketrans("/+", "-_")
_EVENT_CHANGEKEY_TYPE = 0x0F


def to_ews(value: Any) -> Any:
    """An id in EWS's form (None and non-strings unchanged)."""
    return value.translate(_TO_EWS) if isinstance(value, str) else value


def to_graph(value: Any) -> Any:
    """An id in Graph's form, for a path, a body or a filter (None and non-strings unchanged)."""
    return value.translate(_TO_GRAPH) if isinstance(value, str) else value


def path_id(value: Any) -> str:
    """An id as one segment of a Graph path."""
    return quote(to_graph(str(value)), safe="")


def event_changekey_to_ews(value: Any) -> Any:
    """Graph's changeKey of an event with EWS's 8-byte head put back (already EWS's form: unchanged)."""
    if not isinstance(value, str) or not value:
        return value
    try:
        raw = base64.b64decode(value.translate(_TO_EWS), validate=True)
    except (binascii.Error, ValueError):
        return value
    if len(raw) >= 8 and struct.unpack("<II", raw[:8]) == (_EVENT_CHANGEKEY_TYPE, len(raw) - 8):
        return value.translate(_TO_EWS)  # EWS's form already
    return base64.b64encode(struct.pack("<II", _EVENT_CHANGEKEY_TYPE, len(raw)) + raw).decode("ascii")
