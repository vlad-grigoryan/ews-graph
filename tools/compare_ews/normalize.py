"""Turn what exchangelib and ewsgraph return into plain, comparable values.

Rules (the same for both sides):
- datetimes: converted to UTC and truncated (not rounded) to the second, as "YYYY-MM-DDTHH:MM:SSZ".
  A naive datetime is taken as UTC. ISO strings are accepted too (Graph sends up to 7 fraction digits).
- addresses: a Mailbox of either library (anything with .email_address) or a plain str becomes the
  lower-cased address; an empty address is None. Fields in ADDRESS_FIELDS are addresses even as str.
- a field that is missing (no attribute, no key) is None, like exchangelib's unfetched fields. False,
  0 and "" stay what they are: None vs False is a real difference.
- a field ewsgraph refuses with UnsupportedField reads as UNSUPPORTED, so the report says so.
- str subclasses (Body, HTMLBody) become str; lists are normalised element by element.
- body: "text: <the text as is>" or "html: <visible text>". Exchange builds the HTML of some messages
  differently for EWS and for Graph (head, style blocks, comments, line breaks), so HTML is compared
  by what a reader sees: no head/style/script/comments, no tags, entities decoded, whitespace
  collapsed. A body that is None stays None (exchangelib's value for an empty body).
- attachments: one string per attachment, in the order the library returns them: its class, name,
  content type, size, inline flag and, for a file, the SHA-256 of the content (fetching the content
  is an extra request per attachment on the exchangelib side). For an item attachment, the attached
  item: its class, the fields in ATTACHED_ITEM_FIELDS / ATTACHED_MESSAGE_FIELDS and its own
  attachments, one level down (Graph cannot read an item attached to an attached item).
- occurrences of a series (first_occurrence, last_occurrence, modified_occurrences): their start, end
  and original start, without the id (EWS and Graph ids differ); a deleted occurrence: its start. A
  recurrence: its str(), which ewsgraph formats as exchangelib does.
- the pseudo field "class" is the item's class name (MeetingRequest, Message ...).
- items are keyed by message_id (internetMessageId). A repeated id gets " #2", " #3"; an item without
  one gets a key built from its subject and datetime_sent. Both cases add a note.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import html
import re
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass, field
from typing import Any

from ewsgraph.errors import UnsupportedField

from .scenarios import KEY_FIELD

UNSUPPORTED = "<unsupported field>"
ADDRESS_FIELDS = frozenset(
    {"sender", "author", "to_recipients", "cc_recipients", "bcc_recipients", "reply_to", "organizer",
     "received_by"}
)
_FRACTION = re.compile(r"\.(\d+)")
# A contact's entries and its CompleteName, compared attribute by attribute (labels included)
CONTACT_ENTRY_FIELDS = {
    "EmailAddress": ("label", "email"),
    "ImAddress": ("label", "im_address"),
    "PhoneNumber": ("label", "phone_number"),
    "PhysicalAddress": ("label", "street", "city", "state", "country", "zipcode"),
    "CompleteName": ("title", "first_name", "middle_name", "last_name", "suffix", "initials", "full_name",
                     "nickname", "yomi_first_name", "yomi_last_name"),
}


def utc_seconds(value: Any) -> str | None:
    """A datetime (aware or naive = UTC) or ISO string as UTC, truncated to the second."""
    if value is None:
        return None
    if isinstance(value, str):
        # Python 3.10 parses only 3 or 6 fraction digits; Graph sends up to 7
        text = _FRACTION.sub(lambda m: "." + m.group(1)[:6].ljust(6, "0"), value.strip(), count=1)
        value = dt.datetime.fromisoformat(text[:-1] + "+00:00" if text.endswith(("Z", "z")) else text)
    if not isinstance(value, dt.datetime):
        raise TypeError(f"expected a datetime, not {type(value).__name__}")
    offset = value.utcoffset() or dt.timedelta(0)
    # A plain datetime first: exchangelib's EWSDateTime.astimezone() refuses datetime.timezone.utc.
    wall = dt.datetime(value.year, value.month, value.day, value.hour, value.minute, value.second)
    return (wall - offset).strftime("%Y-%m-%dT%H:%M:%SZ")


def address(value: Any) -> str | None:
    """Mailbox (exchangelib or ewsgraph) or str -> lower-cased address; no address -> None."""
    if value is None:
        return None
    if not isinstance(value, str):
        value = getattr(value, "email_address", None)
        if value is None:
            return None
        value = str(value)
    value = value.strip().lower()
    return value or None


def plain(value: Any, *, is_address: bool = False) -> Any:
    """Any field value as a JSON-like plain value (see the module docstring)."""
    if value is None or (isinstance(value, str) and value == UNSUPPORTED):
        return value
    if is_address and isinstance(value, str):
        return address(value)
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        return str(value)
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, dt.datetime):
        return utc_seconds(value)
    if isinstance(value, dt.date):
        return value.isoformat()
    kind = type(value).__name__
    if kind in CONTACT_ENTRY_FIELDS:  # exchangelib's and ewsgraph's classes have the same attributes
        return {name: plain(getattr(value, name, None)) for name in CONTACT_ENTRY_FIELDS[kind]}
    if hasattr(value, "email_address"):
        return address(value)
    if kind in ("ConversationId", "ParentFolderId", "FolderId"):  # exchangelib's objects; ewsgraph's are str
        return str(value.id)
    if kind == "Attendee":
        return {"address": address(value.mailbox) if value.mailbox else None, "response": value.response_type}
    if kind in ("Occurrence", "FirstOccurrence", "LastOccurrence"):
        return {
            "start": plain(value.start),
            "end": plain(value.end),
            "original_start": plain(value.original_start),
        }
    if kind == "DeletedOccurrence":
        return {"start": plain(value.start)}
    if isinstance(value, (list, tuple)):
        return [plain(v, is_address=is_address) for v in value]
    return str(value)


def read_field(obj: Any, name: str) -> Any:
    """The raw value of one field: missing -> None, ewsgraph's UnsupportedField -> UNSUPPORTED."""
    if isinstance(obj, Mapping):
        return obj.get(name)
    try:
        return getattr(obj, name)
    except UnsupportedField:
        return UNSUPPORTED
    except AttributeError:
        return None


_HIDDEN = re.compile(r"<(head|style|script)\b.*?</\1\s*>|<!--.*?-->", re.IGNORECASE | re.DOTALL)
_TAG = re.compile(r"<[^>]*>")
_SPACE = re.compile(r"\s+")


def visible_text(markup: str) -> str:
    """The text a reader sees in HTML: no head/style/script/comments, no tags, entities decoded,
    whitespace (including non-breaking spaces) collapsed to single spaces."""
    text = _TAG.sub(" ", _HIDDEN.sub(" ", markup))
    return _SPACE.sub(" ", html.unescape(text).replace("\xa0", " ")).strip()


def _is_html(value: Any) -> bool:
    """HTMLBody of either library (they are different classes with the same name)."""
    return any(cls.__name__ == "HTMLBody" for cls in type(value).__mro__)


def body_value(value: Any) -> str:
    if _is_html(value):
        return "html: " + visible_text(str(value))
    return "text: " + str(value)


# What is compared of the item inside an ItemAttachment, by the class of that item.
ATTACHED_ITEM_FIELDS = {
    "CalendarItem": ("subject", "start", "end", "is_all_day", "body"),
}
ATTACHED_MESSAGE_FIELDS = (
    "subject", "author", "to_recipients", "cc_recipients", "datetime_sent", "is_draft", "is_read",
    "message_id", "body",
)


def attachment_value(attachment: Any, *, depth: int = 0) -> str:
    kind = type(attachment).__name__
    parts = [kind]
    for name in ("name", "content_type", "size", "is_inline"):
        parts.append(f"{name}={plain(read_field(attachment, name))!r}")
    if kind == "FileAttachment":
        content = read_field(attachment, "content")
        if isinstance(content, (bytes, bytearray)):
            parts.append(f"sha256={hashlib.sha256(content).hexdigest()[:16]}")
        else:
            parts.append(f"content={plain(content)!r}")
    elif kind == "ItemAttachment" and depth == 0:  # Graph cannot read an item two levels down
        parts.append(f"item={attached_item_value(attachment)}")
    return " ".join(parts)


def attached_item_value(attachment: Any) -> str:
    """The attached item: its class and fields, then its own attachments (one level, metadata)."""
    try:
        item = read_field(attachment, "item")  # one request on either side
    except Exception as exc:  # noqa: BLE001 - the report shows what each side raised
        return f"<{type(exc).__name__}>"
    if item is None or (isinstance(item, str) and item == UNSUPPORTED):
        return repr(item)
    kind = type(item).__name__
    names = ATTACHED_ITEM_FIELDS.get(kind, ATTACHED_MESSAGE_FIELDS)
    values = [f"{name}={normalise_field(item, name)!r}" for name in names]
    try:
        nested = read_field(item, "attachments")
    except Exception as exc:  # noqa: BLE001 - e.g. Graph left an attached meeting message's out
        nested = f"<{type(exc).__name__}>"
    if isinstance(nested, str):  # UNSUPPORTED, or the error one side raised
        values.append(f"attachments={nested!r}")
    else:
        values.append(f"attachments={[attachment_value(a, depth=1) for a in nested or []]!r}")
    return f"{kind}({', '.join(values)})"


def attachments_value(value: Any) -> list[str]:
    return [attachment_value(a) for a in value]


def headers_value(value: Any) -> list[str]:
    """Internet headers in their order, as "Name: value"."""
    return [f"{getattr(h, 'name', None)}: {getattr(h, 'value', None)}" for h in value]


# Fields with a normaliser of their own; it gets the raw value unless that is None or UNSUPPORTED.
FIELD_NORMALISERS: dict[str, Callable[[Any], Any]] = {
    "body": body_value,
    "attachments": attachments_value,
    "headers": headers_value,
    "unique_body": body_value,
}


def normalise_field(obj: Any, name: str) -> Any:
    if name == "class":
        return type(obj).__name__
    raw = read_field(obj, name)
    special = FIELD_NORMALISERS.get(name)
    if special is not None and raw is not None and not (isinstance(raw, str) and raw == UNSUPPORTED):
        return special(raw)
    return plain(raw, is_address=name in ADDRESS_FIELDS)


def _unique(key: str, seen: dict[str, int]) -> str:
    seen[key] = seen.get(key, 0) + 1
    return key if seen[key] == 1 else f"{key} #{seen[key]}"


@dataclass
class ItemSet:
    """The normalised items of one side of one step."""

    records: dict[str, dict[str, Any]] = field(default_factory=dict)  # key -> field -> value
    order: list[str] = field(default_factory=list)  # keys in the order the library returned them
    notes: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)  # exceptions exchangelib yielded instead of items

    def __len__(self) -> int:
        return len(self.records)


def describe_error(exc: BaseException, limit: int = 300) -> str:
    from ewsgraph._redaction import redact_url_queries

    text = " ".join(redact_url_queries(str(exc)).split())
    if len(text) > limit:
        text = text[: limit - 3] + "..."
    return f"{type(exc).__name__}: {text}" if text else type(exc).__name__


def item_key(obj: Any, key: str = KEY_FIELD) -> str | None:
    value = read_field(obj, key)
    if isinstance(value, str) and value.strip() and value != UNSUPPORTED:
        return value.strip()
    return None


def normalise_items(items: Iterable[Any], fields: Iterable[str], key: str = KEY_FIELD) -> ItemSet:
    fields = tuple(fields)
    result = ItemSet()
    seen: dict[str, int] = {}
    for obj in items:
        if isinstance(obj, BaseException):  # exchangelib yields per-item errors in the results
            result.errors.append(describe_error(obj))
            continue
        record = {name: normalise_field(obj, name) for name in fields}
        value = item_key(obj, key)
        if value is None:
            subject = plain(read_field(obj, "subject"))
            sent = plain(read_field(obj, "datetime_sent"))
            value = f"(no {key}: subject={subject!r}, sent={sent})"
            result.notes.append(f"an item has no {key}; keyed by subject and datetime_sent: {value}")
        unique = _unique(value, seen)
        if unique != value and seen[value] == 2:
            result.notes.append(f"{key} {value} appears more than once; repeats are keyed {value} #2, ...")
        result.records[unique] = record
        result.order.append(unique)
    return result


@dataclass
class FolderSet:
    """The normalised child folders of one side, keyed by name."""

    records: dict[str, dict[str, Any]] = field(default_factory=dict)
    classes: dict[str, Any] = field(default_factory=dict)  # name -> folder_class (exchangelib only)
    notes: list[str] = field(default_factory=list)

    def __len__(self) -> int:
        return len(self.records)


def is_mail_folder_class(folder_class: Any) -> bool:
    """True for IPF.Note* and for an unknown class (ewsgraph has no folder_class)."""
    if not isinstance(folder_class, str) or folder_class == UNSUPPORTED:
        return True
    return folder_class == "IPF.Note" or folder_class.startswith("IPF.Note.")


def is_contact_folder_class(folder_class: Any) -> bool:
    """True for IPF.Contact itself (a folder a user made) and for an unknown class. Exchange's own
    folders under Contacts have subclasses (IPF.Contact.Company, .GalContacts, .RecipientCache, ...)
    and Graph does not list them (checked on a tenant 14.11.2026)."""
    if not isinstance(folder_class, str) or not folder_class:
        return True
    return folder_class == "IPF.Contact"


def is_calendar_folder_class(folder_class: Any) -> bool:
    """True for IPF.Appointment* and for an unknown class."""
    if not isinstance(folder_class, str) or not folder_class:
        return True
    return folder_class == "IPF.Appointment" or folder_class.startswith("IPF.Appointment.")


def normalise_folders(folders: Iterable[Any], fields: Iterable[str], key: str = "name") -> FolderSet:
    """Folders keyed by `key`: "name" (siblings) or "absolute" (the path, for walk() and glob())."""
    fields = tuple(fields)
    result = FolderSet()
    seen: dict[str, int] = {}
    for folder in folders:
        value = plain(read_field(folder, key))
        record_key = _unique(value if isinstance(value, str) else f"(no {key}: {value!r})", seen)
        if record_key != value:
            result.notes.append(f"folder {key} {value!r} is repeated or missing; keyed {record_key!r}")
        result.records[record_key] = {f: normalise_field(folder, f) for f in fields}
        result.classes[record_key] = read_field(folder, "folder_class")
    return result


FREE_BUSY_DETAILS = ("subject", "location", "is_meeting", "is_recurring", "is_exception", "is_reminder_set",
                     "is_private")  # not the id: EWS's and Graph's id spaces differ (Graph gives none)


def _rule(value: Any) -> Any:
    if value is None:
        return None
    return {name: plain(getattr(value, name, None)) for name in ("bias", "time", "occurrence", "iso_month",
                                                                 "weekday")}


def free_busy_record(view: Any) -> dict[str, Any]:
    """One FreeBusyView (either library's) or the exception standing for it, as plain values."""
    if isinstance(view, BaseException):
        return {"error": type(view).__name__}
    events = []
    for event in getattr(view, "calendar_events", None) or []:
        details = getattr(event, "details", None)
        events.append({
            "start": plain(event.start), "end": plain(event.end), "busy_type": plain(event.busy_type),
            "details": None if details is None
            else {n: plain(getattr(details, n, None)) for n in FREE_BUSY_DETAILS},
        })
    hours = [
        {"weekdays": plain(list(p.weekdays or [])), "start": plain(str(p.start)), "end": plain(str(p.end))}
        for p in getattr(view, "working_hours", None) or []
    ]
    zone = getattr(view, "working_hours_timezone", None)
    return {
        "error": None,
        "view_type": plain(view.view_type),
        "merged": plain(view.merged),
        "events": events or None,
        "working_hours": hours or None,
        "timezone": None if zone is None else {
            "bias": plain(zone.bias),
            "standard": _rule(zone.standard_time),
            "daylight": _rule(zone.daylight_time),
        },
    }
