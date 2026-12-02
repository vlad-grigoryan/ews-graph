"""Exchangelib-style values and converters for the shared field maps."""

from __future__ import annotations

import datetime as dt
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from ..errors import InvalidQuery
from . import _contacts
from ._contacts import COMPOSITE_PROPERTIES
from ._timezones import WINDOWS_TO_IANA

# exchangelib.fields enums (recurrence patterns): from ewsgraph.fields import MONDAY works
FIRST, SECOND, THIRD, FOURTH, LAST = "First", "Second", "Third", "Fourth", "Last"
WEEK_NUMBERS = (FIRST, SECOND, THIRD, FOURTH, LAST)
JANUARY, FEBRUARY, MARCH, APRIL, MAY, JUNE = "January", "February", "March", "April", "May", "June"
JULY, AUGUST, SEPTEMBER, OCTOBER, NOVEMBER, DECEMBER = (
    "July", "August", "September", "October", "November", "December",
)
MONTHS = (JANUARY, FEBRUARY, MARCH, APRIL, MAY, JUNE, JULY, AUGUST, SEPTEMBER, OCTOBER, NOVEMBER, DECEMBER)
MONDAY, TUESDAY, WEDNESDAY, THURSDAY, FRIDAY, SATURDAY, SUNDAY = (
    "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday",
)
WEEKDAY_NAMES = (MONDAY, TUESDAY, WEDNESDAY, THURSDAY, FRIDAY, SATURDAY, SUNDAY)
DAY, WEEK_DAY, WEEKEND_DAY = "Day", "Weekday", "WeekendDay"
EXTRA_WEEKDAY_OPTIONS = (DAY, WEEK_DAY, WEEKEND_DAY)
WEEKDAYS = WEEKDAY_NAMES + EXTRA_WEEKDAY_OPTIONS


class EWSTimeZone(ZoneInfo):
    @classmethod
    def from_ms_id(cls, value):
        return cls(WINDOWS_TO_IANA.get(value, value))

    @classmethod
    def from_timezone(cls, value):
        if value == dt.timezone.utc:
            return cls("UTC")
        key = getattr(value, "key", None) or getattr(value, "zone", None)
        if not key:
            raise ValueError(f"Unsupported timezone: {value!r}")
        return cls(key)

    @classmethod
    def localzone(cls):
        def zone_key(value):
            value = str(value).lstrip(":")
            if "/zoneinfo/" in value:
                value = value.split("/zoneinfo/", 1)[1]
            return value

        configured = os.environ.get("TZ")
        if configured:
            try:
                return cls(zone_key(configured))
            except (ValueError, KeyError) as exc:
                raise ValueError(f"Cannot resolve local IANA timezone from TZ={configured!r}") from exc
        path = Path("/etc/localtime")
        if path.is_symlink():
            target = str(path.resolve())
            if "/zoneinfo/" in target:
                try:
                    return cls(zone_key(target))
                except (ValueError, KeyError):
                    pass
        try:
            from tzlocal import get_localzone_name

            return cls(get_localzone_name())
        except (ImportError, ValueError, KeyError, OSError, RuntimeError) as exc:
            raise ValueError("Cannot determine the local IANA timezone; set TZ to an IANA zone") from exc

    @property
    def ms_id(self):
        return next((k for k, v in WINDOWS_TO_IANA.items() if v == self.key), self.key)


UTC = EWSTimeZone("UTC")


class EWSDate(dt.date):
    def ewsformat(self):
        return self.isoformat()

    @classmethod
    def from_date(cls, value):
        return cls(value.year, value.month, value.day)

    @classmethod
    def from_string(cls, value):
        return cls.fromisoformat(value[:10])


class EWSDateTime(dt.datetime):
    def ewsformat(self):
        if self.utcoffset() is None:
            raise ValueError("Datetime must be timezone-aware")
        return self.isoformat().replace("+00:00", "Z")

    @classmethod
    def from_datetime(cls, value):
        return cls(
            value.year,
            value.month,
            value.day,
            value.hour,
            value.minute,
            value.second,
            value.microsecond,
            tzinfo=value.tzinfo,
            fold=value.fold,
        )

    @classmethod
    def from_string(cls, value):
        parsed = _parse_datetime(value)
        if parsed.utcoffset() is None:
            raise ValueError("Datetime must be timezone-aware")
        return cls.from_datetime(parsed.astimezone(UTC))

    def date(self):
        return EWSDate.from_date(super().date())


def UTC_NOW():
    return EWSDateTime.now(tz=UTC)


class Body(str):
    body_type = "Text"

    def __add__(self, other):
        return type(self)(super().__add__(other))

    def __mod__(self, other):
        return type(self)(super().__mod__(other))

    def format(self, *args, **kwargs):
        return type(self)(super().format(*args, **kwargs))


class HTMLBody(Body):
    body_type = "HTML"


@dataclass
class Mailbox:
    name: str | None = None
    email_address: str | None = None
    routing_type: str = "SMTP"
    mailbox_type: str = "Mailbox"
    item_id: Any = None


@dataclass
class Attendee:
    mailbox: Mailbox | str
    response_type: str = "Unknown"
    last_response_time: dt.datetime | None = None
    proposed_start: dt.datetime | None = None
    proposed_end: dt.datetime | None = None


def _mailbox(value):
    if isinstance(value, str):
        value = Mailbox(email_address=value)
    if not isinstance(value, Mailbox) or not value.email_address:
        raise ValueError("A mailbox requires an email address")
    result = {"address": value.email_address}
    if value.name is not None:
        result["name"] = value.name
    return result


def _read_mailbox(value):
    if value is None:
        return None
    value = value.get("emailAddress", value)
    return Mailbox(name=value.get("name"), email_address=value.get("address"))


# Graph event.type -> exchangelib CalendarItem.type
CALENDAR_ITEM_TYPES = {
    "singleInstance": "Single",
    "occurrence": "Occurrence",
    "exception": "Exception",
    "seriesMaster": "RecurringMaster",
}
# Graph responseStatus.response -> exchangelib Attendee.RESPONSE_TYPES
RESPONSE_TYPES = {
    "none": "Unknown",
    "organizer": "Organizer",
    "tentativelyAccepted": "Tentative",
    "accepted": "Accept",
    "declined": "Decline",
    "notResponded": "NoResponseReceived",
}


def _read_attendee(value):
    status = value.get("status") or {}
    time = status.get("time")
    last = EWSDateTime.from_string(time) if time and not time.startswith("0001-") else None
    return Attendee(
        mailbox=_read_mailbox(value),
        response_type=RESPONSE_TYPES.get(status.get("response"), "Unknown"),
        last_response_time=last,
    )


def _utc(value):
    if not isinstance(value, dt.datetime) or value.utcoffset() is None:
        raise ValueError("Expected a timezone-aware datetime")
    return value.astimezone(dt.timezone.utc).isoformat().replace("+00:00", "Z")


def _parse_datetime(value):
    # Python 3.10 accepts at most six fractional digits; Graph commonly sends seven.
    value = re.sub(r"(\.\d{6})\d+", r"\1", value)
    return dt.datetime.fromisoformat(value.replace("Z", "+00:00"))


_STRING_KINDS = ("str", "text", "importance", "freebusy", "mailbox", "sensitivity", "conversation_id",
                 "parent_folder_id")
# exchangelib Item.sensitivity <-> Graph event.sensitivity (Graph messages have none)
# Graph writes a conversation id in a URL-safe base64 with "-" for EWS's "/" and "_" for "+" (not
# RFC 4648's pairing); the bytes are the same (30 messages on the test tenant, 15.11.2026). ewsgraph
# returns EWS's form, as exchangelib does, and a filter takes either.
_TO_EWS_BASE64 = str.maketrans("-_", "/+")
_TO_GRAPH_BASE64 = str.maketrans("/+", "-_")
SENSITIVITIES = {
    "Normal": "normal", "Personal": "personal", "Private": "private", "Confidential": "confidential",
}
# exchangelib Task.status <-> Graph todoTask.status; status_description as EWS words it (test tenant
# 15.11.2026: "In Progress", "Completed")
TASK_STATUSES = {
    "NotStarted": "notStarted", "InProgress": "inProgress", "Completed": "completed",
    "WaitingOnOthers": "waitingOnOthers", "Deferred": "deferred",
}
TASK_STATUS_DESCRIPTIONS = {
    "notStarted": "Not Started", "inProgress": "In Progress", "completed": "Completed",
    "waitingOnOthers": "Waiting on someone else", "deferred": "Deferred",
}


def _task_day(value):
    """A task's due or start date: To Do keeps a dateTimeTimeZone at midnight UTC for it (a date sent in
    another zone is moved to UTC, and EWS then reads the UTC day: test tenant 15.11.2026)."""
    if isinstance(value, dt.datetime):
        if value.utcoffset() is not None:
            value = value.astimezone(dt.timezone.utc)
        value = value.date()
    if not isinstance(value, dt.date):
        raise ValueError(f"Expected a date, not {value!r}")
    return value.isoformat()


@dataclass(frozen=True)
class SimpleField:
    name: str
    graph_property: str
    filter_path: str | None
    sortable: bool
    read_only: bool
    kind: str
    order_floor: str | None = None

    @property
    def graph_properties(self):
        """Every Graph property behind the field: one, or several for a contact's phones, addresses and
        complete name (what $select needs)."""
        return COMPOSITE_PROPERTIES.get(self.kind, (self.graph_property,))

    def to_odata(self, value):
        try:
            if self.kind == "contact_date":
                return _contacts.write_birthday(value)
            if self.kind == "bool":
                if type(value) is not bool:
                    raise ValueError("Expected bool")
                return "true" if value else "false"
            if self.kind == "datetime":
                return _utc(value)
            if self.kind == "event_datetime":
                # start/dateTime compares as a UTC time (checked on a tenant 11.11.2026, exact bounds too)
                return "'" + _utc(value).removesuffix("Z") + "'"
            if self.kind == "int":
                if type(value) is not int:
                    raise ValueError("Expected integer")
                return str(value)
            if self.kind == "task_date":
                return f"'{_task_day(value)}T00:00:00'"
            if self.kind == "task_status":
                return "'" + _enum_to_graph(value, TASK_STATUSES) + "'"
            if self.kind == "mailbox":
                value = _mailbox(value)["address"]
            if self.kind not in _STRING_KINDS or not isinstance(value, str):
                raise ValueError("Expected a string")
            if self.kind == "importance":
                value = _enum_to_graph(value, {"Low": "low", "Normal": "normal", "High": "high"})
            if self.kind == "sensitivity":
                value = _enum_to_graph(value, SENSITIVITIES)
            if self.kind in ("conversation_id", "parent_folder_id"):
                value = str(value).translate(_TO_GRAPH_BASE64)
            return "'" + value.replace("'", "''") + "'"
        except (TypeError, ValueError) as exc:
            raise InvalidQuery(f"{self.name}: {exc}") from exc

    def from_graph(self, item):
        if self.kind in COMPOSITE_PROPERTIES:
            return _contacts.read_composite(self.kind, item)
        value = item.get(self.graph_property)
        if self.kind == "task_is_recurring":
            return bool(value)  # To Do leaves recurrence out of a task without one; EWS reads False
        if self.kind == "task_mapi":
            return None  # set by the Task model from the extended properties (items/_task.py)
        if value is None:
            return None
        if self.kind == "task_status":
            return {v: k for k, v in TASK_STATUSES.items()}.get(value, value)
        if self.kind == "task_status_description":
            return TASK_STATUS_DESCRIPTIONS.get(value, value)
        if self.kind == "task_is_complete":
            return value == "completed"
        if self.kind == "task_date":
            moment = _parse_datetime(value["dateTime"])
            if moment.tzinfo is None:
                moment = moment.replace(tzinfo=EWSTimeZone.from_ms_id(value.get("timeZone") or "UTC"))
            return EWSDate.from_date(moment.astimezone(dt.timezone.utc).date())
        if self.kind in ("task_body", "task_text_body"):
            content = value.get("content")
            if not content:
                return None
            if self.kind == "task_text_body":
                return content
            return HTMLBody(content) if value.get("contentType", "").lower() == "html" else Body(content)
        if self.kind == "task_recurrence":
            from ..recurrence import TaskRecurrence
            from ..recurrence import from_graph as recurrence_from_graph

            found = recurrence_from_graph(value)
            return None if found is None else TaskRecurrence(pattern=found.pattern, boundary=found.boundary)
        if self.kind == "text":
            return value or None  # Graph sends "" for an empty contact field, exchangelib None
        if self.kind == "contact_body":
            return Body(value) if value else None  # a contact's notes: plain text
        if self.kind == "contact_date":
            return _contacts.read_birthday(value)
        if self.kind == "email_addresses":
            return _contacts.read_email_addresses(value)
        if self.kind == "im_addresses":
            return _contacts.read_im_addresses(value)
        if self.kind == "datetime":
            return EWSDateTime.from_string(value)
        if self.kind == "event_datetime":
            zone = EWSTimeZone.from_ms_id(value["timeZone"])
            parsed = _parse_datetime(value["dateTime"])
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=zone)
            else:
                parsed = parsed.astimezone(zone)
            return EWSDateTime.from_datetime(parsed)
        # Empty means None, as in exchangelib: Exchange leaves an empty list or body out of the EWS
        # response, while Graph sends [] or "".
        if self.kind == "body":
            if not value.get("content"):
                return None
            cls = HTMLBody if value.get("contentType", "").lower() == "html" else Body
            return cls(value["content"])
        if self.kind == "mailbox":
            return _read_mailbox(value)
        if self.kind == "mailboxes":
            return [_read_mailbox(v) for v in value] or None
        if self.kind.endswith("_attendees"):
            category = self.kind.removesuffix("_attendees")
            return [
                _read_attendee(v) for v in value if v.get("type", "required") == category
            ] or None
        if self.kind == "recurrence":
            from ..recurrence import from_graph as recurrence_from_graph

            return recurrence_from_graph(value)
        if self.kind == "calendar_item_type":
            return CALENDAR_ITEM_TYPES.get(value, value)
        if self.kind == "is_recurring":
            # EWS sets IsRecurring on occurrences and exceptions only, not on the series master
            # (checked on a tenant 11.11.2026)
            return value in ("occurrence", "exception")
        if self.kind == "response_type":
            return RESPONSE_TYPES.get((value or {}).get("response"), "Unknown")
        if self.kind == "strings":
            return list(value) or None
        if self.kind == "location":
            return value.get("displayName") or None  # Graph sends "" for no location, exchangelib None
        if self.kind == "importance":
            return {"low": "Low", "normal": "Normal", "high": "High"}.get(value, value)
        if self.kind == "sensitivity":
            return {v: k for k, v in SENSITIVITIES.items()}.get(value, value)
        if self.kind in ("conversation_id", "parent_folder_id"):
            from ..properties import ConversationId, ParentFolderId

            if self.kind == "conversation_id":
                return ConversationId(value.translate(_TO_EWS_BASE64))
            return ParentFolderId(value.translate(_TO_EWS_BASE64))  # EWS's form (ewsgraph._ids)
        if self.kind == "ical_uid":
            from ..properties import uid_from_ical_uid

            return uid_from_ical_uid(value)
        if self.kind == "freebusy":
            return {
                "free": "Free",
                "tentative": "Tentative",
                "busy": "Busy",
                "oof": "OOF",
                "workingElsewhere": "WorkingElsewhere",
                "unknown": "Unknown",
            }.get(value, value)
        return value

    def to_graph(self, value):
        if self.kind in COMPOSITE_PROPERTIES:
            return _contacts.write_composite(self.kind, value)
        if self.kind == "email_addresses":
            return {self.graph_property: _contacts.write_email_addresses(value)}
        if self.kind == "im_addresses":
            return {self.graph_property: _contacts.write_im_addresses(value)}
        if value is None:
            return {self.graph_property: None}
        if self.kind == "contact_date":
            return {self.graph_property: _contacts.write_birthday(value)}
        if self.kind == "contact_body":
            if not isinstance(value, str):
                raise ValueError("A contact's body (its notes) must be a string")
            return {self.graph_property: str(value)}  # personalNotes is plain text
        if self.kind == "task_body":
            if isinstance(value, HTMLBody):
                from ..errors import UnsupportedFeature

                raise UnsupportedFeature(
                    "A task's body cannot be HTML: Microsoft To Do keeps plain text and turns HTML into "
                    "text (test tenant, 15.11.2026).",
                    reason="To Do task bodies are plain text", replacement="Body(text) or a plain str",
                )
            if not isinstance(value, str):
                raise ValueError("Body must be a string")
            return {self.graph_property: {"contentType": "text", "content": str(value)}}
        if self.kind == "task_date":
            return {self.graph_property: {"dateTime": f"{_task_day(value)}T00:00:00", "timeZone": "UTC"}}
        if self.kind == "task_status":
            return {self.graph_property: _enum_to_graph(value, TASK_STATUSES)}
        if self.kind == "task_recurrence":
            from ..recurrence import to_graph as recurrence_to_graph

            return {self.graph_property: recurrence_to_graph(value)}
        if self.kind == "datetime":
            value = _utc(value)
        elif self.kind == "event_datetime" and type(value) in (dt.date, EWSDate):
            # All-day event (exchangelib's EWSDate): midnight; exchangelib's end date is the last day itself,
            # Graph's end is the midnight after it. Graph keeps all-day events in UTC whatever zone is sent.
            day = value + dt.timedelta(days=1) if self.name == "end" else value
            value = {"dateTime": f"{day.isoformat()}T00:00:00", "timeZone": "UTC"}
        elif self.kind == "event_datetime":
            if not isinstance(value, dt.datetime) or value.utcoffset() is None:
                raise ValueError("Calendar datetimes must be timezone-aware")
            zone = getattr(value.tzinfo, "key", None)
            if not zone:
                value = value.astimezone(UTC)
                zone = "UTC"
            value = {"dateTime": value.replace(tzinfo=None).isoformat(), "timeZone": zone}
        elif self.kind == "body":
            if not isinstance(value, str):
                raise ValueError("Body must be a string")
            value = {"contentType": "html" if isinstance(value, HTMLBody) else "text", "content": str(value)}
        elif self.kind == "mailbox":
            value = {"emailAddress": _mailbox(value)}
        elif self.kind == "mailboxes":
            value = [{"emailAddress": _mailbox(v)} for v in value]
        elif self.kind.endswith("_attendees"):
            category = self.kind.removesuffix("_attendees")
            value = [
                {"emailAddress": _mailbox(v.mailbox if isinstance(v, Attendee) else v), "type": category}
                for v in value
            ]
        elif self.kind == "location":
            value = {"displayName": value}
        elif self.kind == "recurrence":
            from ..recurrence import to_graph as recurrence_to_graph

            value = recurrence_to_graph(value)
        elif self.kind == "importance":
            value = _enum_to_graph(value, {"Low": "low", "Normal": "normal", "High": "high"})
        elif self.kind == "sensitivity":
            value = _enum_to_graph(value, SENSITIVITIES)
        elif self.kind == "freebusy":
            value = _enum_to_graph(
                value,
                {
                    "Free": "free",
                    "Tentative": "tentative",
                    "Busy": "busy",
                    "OOF": "oof",
                    "WorkingElsewhere": "workingElsewhere",
                    "Unknown": "unknown",
                },
            )
        return {self.graph_property: value}


def _enum_to_graph(value, mapping):
    if value not in mapping:
        raise ValueError(f"Invalid value {value!r}; expected one of {tuple(mapping)}")
    return mapping[value]


@dataclass(frozen=True)
class FieldPath:
    """exchangelib's FieldPath (a field, its label and subfield, for indexed fields): accepted so that
    code naming it imports. ewsgraph's queries take field names (``only("phone_numbers")``)."""

    field: Any = None
    label: str | None = None
    subfield: Any = None


def __getattr__(name: str) -> Any:
    if name == "ExtendedPropertyField":  # exchangelib.fields name; defined with the items
        from ..items._extended import ExtendedPropertyField

        return ExtendedPropertyField
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
