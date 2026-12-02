"""A series master's occurrences: first_occurrence, last_occurrence, modified_occurrences,
deleted_occurrences and occurrence(index), on Microsoft Graph v1.0.

Graph v1.0 lists the occurrences that exist (``/events/{id}/instances``, a window of at most five
years, checked on a tenant 11.11.2026), but not the deleted ones, and it has no first/last
occurrence properties. Exchange keeps all of this in the series' recurrence blob, MAPI property
PidLidAppointmentRecur ([MS-OXOCAL] 2.2.1.44), which Graph returns as a binary extended property.
EWS reads its FirstOccurrence, LastOccurrence, ModifiedOccurrences and DeletedOccurrences from the
same blob, so ewsgraph does too:

- deleted occurrences: the blob's deleted dates, less the original dates of modified occurrences
  (Exchange records a modified occurrence as deleted and modified), at the series' start time in
  its recurrence time zone;
- the last occurrence: the blob's end date (for a numbered series, the date of its last
  occurrence), none for a series without end, as in EWS;
- ids, starts and ends: from instances, in windows of four years.

Request cost, on first access per item: one GET for the blob, then one instances request (more
for occurrence(index) far into a series).
"""

from __future__ import annotations

import base64
import datetime as dt
import struct
from dataclasses import dataclass, field

from .._ids import path_id
from ..fields import UTC, EWSDateTime, EWSTimeZone

RECURRENCE_BLOB = "Binary {00062002-0000-0000-C000-000000000046} Id 0x8216"
_EPOCH = dt.datetime(1601, 1, 1)
_NO_END = (0x2023, 0xFFFFFFFF)
WINDOW = dt.timedelta(days=4 * 365)  # Graph's instances window is at most five years
INSTANCE_SELECT = "id,changeKey,start,end,originalStart,type"


@dataclass
class SeriesBlob:
    """The parts of PidLidAppointmentRecur that EWS's occurrence fields come from. Dates and times
    are minutes since 1601-01-01 in the series' recurrence time zone."""

    end_type: int
    deleted: list[int] = field(default_factory=list)
    modified: list[int] = field(default_factory=list)
    start_date: int = 0
    end_date: int = 0
    start_offset: int = 0
    end_offset: int = 0
    exception_original_starts: list[int] = field(default_factory=list)

    @property
    def has_end(self) -> bool:
        return self.end_type not in _NO_END

    @property
    def deleted_only(self) -> list[int]:
        """Dates of occurrences that were deleted, not modified."""
        modified_days = {start - start % 1440 for start in self.exception_original_starts}
        return sorted(d for d in self.deleted if d not in modified_days)


class _Reader:
    def __init__(self, raw: bytes):
        self.raw, self.pos = raw, 0

    def take(self, fmt: str) -> int:
        size = struct.calcsize(fmt)
        if self.pos + size > len(self.raw):
            raise ValueError("PidLidAppointmentRecur is shorter than its fields")
        (value,) = struct.unpack_from(fmt, self.raw, self.pos)
        self.pos += size
        return value

    def u16(self) -> int:
        return self.take("<H")

    def u32(self) -> int:
        return self.take("<I")

    def skip(self, size: int) -> None:
        self.pos += size


def parse_blob(raw: bytes) -> SeriesBlob:
    """[MS-OXOCAL] 2.2.1.44.1 RecurrencePattern and 2.2.1.44.2 AppointmentRecurrencePattern, up to the
    ExceptionInfo array (the ExtendedException data after it is not needed)."""
    r = _Reader(raw)
    r.skip(4)  # ReaderVersion, WriterVersion
    r.u16()  # RecurFrequency
    pattern_type = r.u16()
    r.skip(2 + 4 + 4 + 4)  # CalendarType, FirstDateTime, Period, SlidingFlag
    if pattern_type in (0x0001, 0x0002, 0x0004, 0x000A, 0x000C):
        r.skip(4)  # week: DayOfWeek mask; month: Day
    elif pattern_type in (0x0003, 0x000B):
        r.skip(8)  # monthNth: DayOfWeek mask, N
    blob = SeriesBlob(end_type=r.u32())
    r.skip(4 + 4)  # OccurrenceCount, FirstDOW
    blob.deleted = [r.u32() for _ in range(r.u32())]
    blob.modified = [r.u32() for _ in range(r.u32())]
    blob.start_date, blob.end_date = r.u32(), r.u32()
    r.skip(4 + 4)  # ReaderVersion2, WriterVersion2
    blob.start_offset, blob.end_offset = r.u32(), r.u32()
    for _ in range(r.u16()):  # ExceptionInfo
        r.skip(4 + 4)  # StartDateTime, EndDateTime
        blob.exception_original_starts.append(r.u32())
        flags = r.u16()
        if flags & 0x0001:  # ARO_SUBJECT
            r.u16()
            r.skip(r.u16())
        for bit in (0x0002, 0x0004, 0x0008):  # meeting type, reminder delta, reminder set
            if flags & bit:
                r.skip(4)
        if flags & 0x0010:  # ARO_LOCATION
            r.u16()
            r.skip(r.u16())
        for bit in (0x0020, 0x0040, 0x0080, 0x0100):  # busy status, attachment, subtype, colour
            if flags & bit:
                r.skip(4)
    return blob


def local_minutes_to_utc(minutes: int, zone: dt.tzinfo) -> EWSDateTime:
    local = (_EPOCH + dt.timedelta(minutes=minutes)).replace(tzinfo=zone)
    return EWSDateTime.from_datetime(local.astimezone(UTC))


def recurrence_zone(recurrence: dict | None) -> dt.tzinfo:
    name = ((recurrence or {}).get("range") or {}).get("recurrenceTimeZone") or "UTC"
    try:
        return EWSTimeZone.from_ms_id(name)
    except (ValueError, KeyError):
        return UTC


@dataclass
class SeriesInfo:
    blob: SeriesBlob
    zone: dt.tzinfo
    start: EWSDateTime  # the range start date at midnight, recurrence time zone, in UTC

    @property
    def end(self) -> EWSDateTime | None:
        """The day after the series' last date, in UTC; None for a series without end."""
        if not self.blob.has_end:
            return None
        return local_minutes_to_utc(self.blob.end_date + 1440, self.zone)

    def deleted_starts(self) -> list[EWSDateTime]:
        return [
            local_minutes_to_utc(day + self.blob.start_offset, self.zone) for day in self.blob.deleted_only
        ]

    def modified_window(self) -> tuple[EWSDateTime, EWSDateTime] | None:
        if not self.blob.modified:
            return None
        first = local_minutes_to_utc(min(self.blob.modified), self.zone) - dt.timedelta(days=1)
        last = local_minutes_to_utc(max(self.blob.modified), self.zone) + dt.timedelta(days=2)
        return first, last


def load_series(item) -> SeriesInfo | None:
    """The series data of a master (one GET), or None when the item is not a series master."""
    params = {
        "$select": "id,type,recurrence",
        "$expand": f"singleValueExtendedProperties($filter=id eq '{RECURRENCE_BLOB}')",
    }
    data = item._call("GET", item._event_path(), params=params).json or {}
    if data.get("type") != "seriesMaster" or not data.get("recurrence"):
        return None
    props = data.get("singleValueExtendedProperties") or []
    if not props:
        raise ValueError(
            "Graph returned a series master without its recurrence data (PidLidAppointmentRecur)"
        )
    blob = parse_blob(base64.b64decode(props[0]["value"]))
    zone = recurrence_zone(data["recurrence"])
    return SeriesInfo(blob=blob, zone=zone, start=local_minutes_to_utc(blob.start_date, zone))


def instances(
    item, start: dt.datetime, end: dt.datetime, *, order: str | None = None, top: int | None = None
):
    """Rows of /events/{id}/instances between start and end, in windows of WINDOW."""
    from ..contracts import GraphRequest

    path = f"{item.account.mailbox_path}/events/{path_id(item.id)}/instances"
    windows = []
    low = start
    while low < end:
        windows.append((low, min(end, low + WINDOW)))
        low += WINDOW
    if order and order.endswith(" desc"):
        windows.reverse()
    found = 0
    for low, high in windows:
        params = {
            "startDateTime": _z(low),
            "endDateTime": _z(high),
            "$select": INSTANCE_SELECT,
            "$top": str(top or 500),
        }
        if order:
            params["$orderby"] = order
        request = GraphRequest("GET", path, params=params, mailbox=item.account.primary_smtp_address)
        for row in item.account.transport.paginate(request, limit=(top - found) if top else None):
            yield row
            found += 1
        if top and found >= top:
            return


def _z(value: dt.datetime) -> str:
    return value.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
