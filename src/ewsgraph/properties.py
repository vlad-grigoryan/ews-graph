"""exchangelib's ItemId and UID (exchangelib.properties).

ItemId holds an item ID and change key, in EWS's form as ewsgraph gives every id (ewsgraph._ids:
Graph's ids are EWS's in another base64 alphabet). UID is exchangelib's encoder for calendar UIDs,
byte for byte.
"""

from __future__ import annotations

import binascii
import codecs
import struct
from dataclasses import dataclass

from ._planned import DLMailbox, Room, RoomList  # noqa: F401  (exchangelib.properties names)
from .fields import Attendee, Body, FieldPath, HTMLBody, Mailbox  # noqa: F401  (exchangelib.properties names)
from .rules import (  # noqa: F401  (exchangelib.properties names)
    Actions,
    Address,
    Conditions,
    CopyToFolder,
    Exceptions,
    MoveToFolder,
    Rule,
    WithinDateRange,
    WithinSizeRange,
)


def uid_from_ical_uid(value: str | None) -> str | None:
    """exchangelib's CalendarItem.uid (EWS UID) from Graph's event.iCalUId.

    iCalUId is the event's GlobalObjectId in hex, which differs per occurrence: bytes 16-19 hold the
    occurrence's date. EWS gives the series' id, the same for every occurrence: those bytes zeroed. An
    event created with a UID of its own (exchangelib's CalendarItem(uid=...), an imported .ics) keeps
    it in the id after the "vCal-Uid" marker, and EWS returns that UID itself. Checked against EWS on
    the test tenant, 14.11.2026.
    """
    if not value:
        return None
    try:
        raw = bytes.fromhex(value)
    except ValueError:
        return value
    if len(raw) < 40 or binascii.hexlify(raw[:16]) != UID._HEADER:
        return value
    (size,) = struct.unpack("<I", raw[36:40])
    data = raw[40:40 + size]
    marker = b"vCal-Uid\x01\x00\x00\x00"
    if data.startswith(marker):
        return data[len(marker):].split(b"\x00", 1)[0].decode("utf-8", "replace")
    return (raw[:16] + b"\x00\x00\x00\x00" + raw[20:]).hex().upper()


@dataclass
class MessageHeader:
    """One internet header of a message (exchangelib.properties.MessageHeader): item.headers."""

    name: str | None = None
    value: str | None = None


@dataclass
class ItemId:
    id: str
    changekey: str | None = None


class _IdString(str):
    """exchangelib's id objects (ConversationId(id=...), ParentFolderId) that are the id string too:
    ``item.conversation_id.id`` and ``filter(conversation_id=ConversationId(id=x))`` work, and so does
    the plain string ewsgraph used before."""

    changekey: str | None

    def __new__(cls, id: str | None = None, changekey: str | None = None):
        obj = super().__new__(cls, id or "")
        obj.changekey = changekey
        return obj

    @property
    def id(self) -> str:
        return str(self)

    def __repr__(self) -> str:
        return f"{type(self).__name__}(id={str(self)!r}, changekey={self.changekey!r})"


class ConversationId(_IdString):
    """exchangelib.properties.ConversationId: item.conversation_id (Graph conversationId)."""


class ParentFolderId(_IdString):
    """exchangelib.properties.ParentFolderId: item.parent_folder_id (Graph parentFolderId)."""


class FolderId(_IdString):
    """exchangelib.properties.FolderId: a folder's id; SingleFolderQuerySet(account, folder=FolderId(...))."""


@dataclass
class DistinguishedFolderId:
    """exchangelib.properties.DistinguishedFolderId: a well-known folder by name ("inbox", "calendar",
    "msgfolderroot"...), in the account's mailbox or another one; SingleFolderQuerySet takes it."""

    id: str
    changekey: str | None = None
    mailbox: object = None


class UID(bytes):
    """Encodes a calendar UID as a GlobalObjectId, the same bytes exchangelib produces."""

    _HEADER = binascii.hexlify(
        bytearray(
            (0x04, 0x00, 0x00, 0x00, 0x82, 0x00, 0xE0, 0x00, 0x74, 0xC5, 0xB7, 0x10, 0x1A, 0x82, 0xE0, 0x08)
        )
    )
    _EXCEPTION_REPLACEMENT_TIME = binascii.hexlify(bytearray((0, 0, 0, 0)))
    _CREATION_TIME = binascii.hexlify(bytearray((0, 0, 0, 0, 0, 0, 0, 0)))
    _RESERVED = binascii.hexlify(bytearray((0, 0, 0, 0, 0, 0, 0, 0)))

    def __new__(cls, uid: str) -> UID:
        payload = binascii.hexlify(bytearray(f"vCal-Uid\x01\x00\x00\x00{uid}\x00".encode("ascii")))
        length = binascii.hexlify(bytearray(struct.pack("<I", len(payload) // 2)))
        encoding = b"".join(
            [cls._HEADER, cls._EXCEPTION_REPLACEMENT_TIME, cls._CREATION_TIME, cls._RESERVED, length, payload]
        )
        return super().__new__(cls, codecs.decode(encoding, "hex"))

    @classmethod
    def to_global_object_id(cls, uid: str) -> bytes:
        """A UID as EWS returns it (hex) in GlobalObjectId form."""
        return binascii.unhexlify(uid)


@dataclass
class CompleteName:
    """exchangelib's Contact.complete_name (read-only): the name parts Graph keeps on a contact."""

    title: str | None = None
    first_name: str | None = None
    middle_name: str | None = None
    last_name: str | None = None
    suffix: str | None = None
    initials: str | None = None
    full_name: str | None = None
    nickname: str | None = None
    yomi_first_name: str | None = None
    yomi_last_name: str | None = None


# --- free/busy (exchangelib.properties): what account.protocol.get_free_busy_info() returns -----------


@dataclass
class CalendarEventDetails:
    """What a Detailed view tells about one busy period. Graph has no id for it (EWS gives one)."""

    id: str | None = None
    subject: str | None = None
    location: str | None = None
    is_meeting: bool | None = None
    is_recurring: bool | None = None
    is_exception: bool | None = None
    is_reminder_set: bool | None = None
    is_private: bool | None = None


@dataclass
class CalendarEvent:
    start: object = None
    end: object = None
    busy_type: str = "Busy"
    details: CalendarEventDetails | None = None


@dataclass
class WorkingPeriod:
    weekdays: list | None = None  # ISO day numbers, as exchangelib keeps them: 1 is Monday
    start: object = None  # datetime.time
    end: object = None


@dataclass
class _TimeZoneTransition:
    bias: int | None = None  # minutes, relative to TimeZone.bias
    time: object = None  # datetime.time, local time when the change happens
    occurrence: int | None = None  # the n-th weekday of the month; 5 is the last
    iso_month: int | None = None
    weekday: int | None = None  # ISO: Monday is 1


@dataclass
class StandardTime(_TimeZoneTransition):
    pass


@dataclass
class DaylightTime(_TimeZoneTransition):
    pass


@dataclass
class TimeZone:
    """EWS's availability time zone: bias is the negated standard offset from UTC, in minutes."""

    bias: int | None = None
    standard_time: StandardTime | None = None
    daylight_time: DaylightTime | None = None


@dataclass
class FreeBusyView:
    view_type: str | None = None
    merged: str | None = None  # one digit per interval: 0 free, 1 tentative, 2 busy, 3 OOF, 4 no data
    calendar_events: list | None = None
    working_hours: list | None = None
    working_hours_timezone: TimeZone | None = None
