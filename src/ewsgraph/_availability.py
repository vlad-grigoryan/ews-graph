"""account.protocol.get_free_busy_info(): exchangelib's GetUserAvailability on Graph's getSchedule.

POST /users/{mailbox}/calendar/getSchedule takes the addresses, a time window and an interval, and
answers per address with its schedule items, a merged availability string and its working hours.
Checked against exchangelib over EWS on a tenant 14.11.2026, for UTC and Europe/Berlin windows:
- the merged string is the same, digit for digit (0 free, 1 tentative, 2 busy, 3 OOF; an event
  shown as working elsewhere is 0 in both);
- the events are the same: start and end in the zone of the request (exchangelib gives them in
  start.tzinfo), busy type, subject and the is_* flags. Graph gives no id for them (EWS does);
- an address without a mailbox is responseCode 5009 with EWS's own message; exchangelib puts
  ErrorMailRecipientNotFound in its place, and so does ewsgraph;
- Graph's getSchedule can lag a few seconds behind an event that was just created.
Working hours (WorkingPeriod and its TimeZone) are mapped from Graph's workingHours; the test
mailbox has none set, in Graph and in EWS alike, so that part is checked offline only.
"""

from __future__ import annotations

import datetime as dt
from typing import Any

from . import errors
from .contracts import GraphRequest

REQUESTED_VIEWS = ("MergedOnly", "FreeBusy", "FreeBusyMerged", "Detailed", "DetailedMerged")
ATTENDEE_TYPES = ("Optional", "Organizer", "Required", "Resource", "Room")
SCHEDULES_PER_REQUEST = 20
BUSY_TYPES = {
    "free": "Free",
    "tentative": "Tentative",
    "busy": "Busy",
    "oof": "OOF",
    "workingElsewhere": "WorkingElsewhere",
    "unknown": "NoData",
}
WEEKDAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
PERMISSION = "Calendars.Read"


def get_free_busy_info(
    account, accounts, start, end, merged_free_busy_interval=30, requested_view="DetailedMerged"
):
    """A generator of FreeBusyView objects (or the exception for an address), in the order asked."""
    for name, value in (("start", start), ("end", end)):
        if not isinstance(value, dt.datetime) or value.utcoffset() is None:
            raise ValueError(f"'{name}' must be a timezone-aware datetime, not {value!r}")
    if start >= end:
        raise ValueError(f"'start' must be less than 'end' ({start} -> {end})")
    if type(merged_free_busy_interval) is not int or not 5 <= merged_free_busy_interval <= 1440:
        raise ValueError(
            f"'merged_free_busy_interval' must be an integer from 5 to 1440, not "
            f"{merged_free_busy_interval!r}"
        )
    if requested_view not in REQUESTED_VIEWS:
        raise ValueError(f"'requested_view' must be one of {REQUESTED_VIEWS}, not {requested_view!r}")
    addresses = [_address(entry) for entry in accounts]
    zone_name = _windows_zone(start.tzinfo)
    results: list[Any] = []
    for first in range(0, len(addresses), SCHEDULES_PER_REQUEST):
        chunk = addresses[first : first + SCHEDULES_PER_REQUEST]
        body = {
            "schedules": chunk,
            "startTime": {"dateTime": _local(start, start.tzinfo), "timeZone": zone_name},
            "endTime": {"dateTime": _local(end, start.tzinfo), "timeZone": zone_name},
            "availabilityViewInterval": merged_free_busy_interval,
        }
        request = GraphRequest(
            "POST",
            f"{account.mailbox_path}/calendar/getSchedule",
            json=body,
            headers={"Prefer": f'outlook.timezone="{zone_name}"'},
            mailbox=account.primary_smtp_address,
            idempotent=True,  # it only reads
        )
        try:
            answer = account.transport.send(request).json or {}
        except errors.ErrorAccessDenied as exc:
            from .items._permissions import missing_permission

            raise missing_permission(exc, PERMISSION, account) from exc
        rows = list(answer.get("value") or [])
        for n, address in enumerate(chunk):
            row = rows[n] if n < len(rows) else None
            if row is None or (row.get("scheduleId") or "").casefold() != address.casefold():
                row = next(
                    (r for r in rows if (r.get("scheduleId") or "").casefold() == address.casefold()), None
                )
            results.append(_view(row, address, requested_view, start.tzinfo))
    yield from results


def _address(entry: Any) -> str:
    try:
        who, attendee_type, exclude_conflicts = entry
    except (TypeError, ValueError):
        raise ValueError(
            f"Expected an (account, attendee_type, exclude_conflicts) tuple, not {entry!r:.80}"
        ) from None
    if attendee_type not in ATTENDEE_TYPES:
        raise ValueError(f"attendee_type must be one of {ATTENDEE_TYPES}, not {attendee_type!r}")
    address = who if isinstance(who, str) else getattr(who, "primary_smtp_address", None)
    if not isinstance(address, str) or "@" not in address:
        raise ValueError(f"Expected an Account or an e-mail address, not {who!r:.80}")
    return address


def _windows_zone(tzinfo: Any) -> str:
    """The Windows zone name Graph takes (and answers in) for this tzinfo."""
    from .fields import EWSTimeZone

    if tzinfo is dt.timezone.utc or getattr(tzinfo, "key", None) in ("UTC", "Etc/UTC"):
        return "UTC"
    try:
        return EWSTimeZone.from_timezone(tzinfo).ms_id
    except ValueError as exc:
        raise ValueError(
            f"get_free_busy_info() needs a named time zone (zoneinfo or EWSTimeZone), not {tzinfo!r}"
        ) from exc


def _local(value: dt.datetime, tzinfo: Any) -> str:
    return value.astimezone(tzinfo).replace(tzinfo=None).isoformat()


def _view(row: Any, address: str, requested_view: str, tzinfo: Any) -> Any:
    from .properties import CalendarEvent, CalendarEventDetails, FreeBusyView

    if row is None:
        return errors.EWSError(f"Graph's getSchedule answer has nothing for {address}")
    if row.get("error"):
        problem = row["error"]
        message = problem.get("message") or f"Graph could not read the schedule of {address}"
        if str(problem.get("responseCode")) == "5009":
            return errors.ErrorMailRecipientNotFound(message)
        return errors.EWSError(f"{message} (responseCode {problem.get('responseCode')})")
    events = None
    if requested_view != "MergedOnly":
        events = []
        for item in row.get("scheduleItems") or []:
            details = None
            if requested_view.startswith("Detailed"):
                details = CalendarEventDetails(
                    id=None,
                    subject=item.get("subject") or None,
                    location=item.get("location") or None,
                    is_meeting=item.get("isMeeting"),
                    is_recurring=item.get("isRecurring"),
                    is_exception=item.get("isException"),
                    is_reminder_set=item.get("isReminderSet"),
                    is_private=item.get("isPrivate"),
                )
            events.append(
                CalendarEvent(
                    start=_when(item.get("start"), tzinfo),
                    end=_when(item.get("end"), tzinfo),
                    busy_type=BUSY_TYPES.get(item.get("status"), "Busy"),
                    details=details,
                )
            )
        events = events or None  # exchangelib: no CalendarEventArray is None
    working_hours, zone = _working_hours(row.get("workingHours"))
    return FreeBusyView(
        view_type=requested_view,
        merged=row.get("availabilityView")
        if requested_view.endswith("Merged") or requested_view == "MergedOnly"
        else None,
        calendar_events=events,
        working_hours=working_hours,
        working_hours_timezone=zone,
    )


def _when(value: Any, tzinfo: Any) -> Any:
    from .fields import EWSDateTime, _parse_datetime

    if not value or not value.get("dateTime"):
        return None
    local = _parse_datetime(value["dateTime"]).replace(tzinfo=None)  # in the zone asked for (Prefer header)
    return EWSDateTime.from_datetime(local.replace(tzinfo=tzinfo))


# --- working hours --------------------------------------------------------------------------------


def _working_hours(value: Any) -> tuple[list | None, Any]:
    from .properties import WorkingPeriod

    if not value or not value.get("daysOfWeek"):
        return None, None
    names = [d.capitalize() for d in value.get("daysOfWeek") or []]
    days = sorted(WEEKDAYS.index(d) + 1 for d in names if d in WEEKDAYS)  # exchangelib: 1 is Monday
    period = WorkingPeriod(
        weekdays=days, start=_clock(value.get("startTime")), end=_clock(value.get("endTime"))
    )
    return [period], _time_zone(value.get("timeZone") or {})


def _clock(value: Any) -> dt.time | None:
    if not isinstance(value, str) or not value:
        return None
    hours, minutes, *_ = value.split(":")
    return dt.time(int(hours), int(minutes))


def _time_zone(value: dict) -> Any:
    """Graph's timeZone of the working hours as EWS's TimeZone: a customTimeZone carries the rules,
    a named one (Windows or IANA name) is computed from the tz database."""
    from .properties import TimeZone

    if value.get("@odata.type") == "#microsoft.graph.customTimeZone" or "standardOffset" in value:
        return TimeZone(
            bias=value.get("bias"),
            standard_time=_custom_transition(value.get("standardOffset"), 0, standard=True),
            daylight_time=_custom_transition(
                value.get("daylightOffset"),
                (value.get("daylightOffset") or {}).get("daylightBias", 0) or 0,
                standard=False,
            ),
        )
    name = value.get("name")
    if not name:
        return None
    return rules_for(name, dt.date.today().year)


def _custom_transition(value: Any, bias: int, *, standard: bool) -> Any:
    from .properties import DaylightTime, StandardTime

    if not value:
        return None
    cls = StandardTime if standard else DaylightTime
    day = value.get("dayOfWeek")
    return cls(
        bias=bias,
        time=_clock(value.get("time")),
        occurrence=value.get("dayOccurrence"),
        iso_month=value.get("month"),
        weekday=WEEKDAYS.index(day.capitalize()) + 1 if isinstance(day, str) else None,
    )


def rules_for(name: str, year: int) -> Any:
    """EWS's TimeZone for a zone name in `year`: bias, and the standard/daylight rules from the
    transitions the tz database has that year (None for a zone without daylight saving time)."""
    from .fields import EWSTimeZone
    from .properties import DaylightTime, StandardTime, TimeZone

    try:
        zone = EWSTimeZone.from_ms_id(name)
    except (KeyError, ValueError):
        return None
    changes = []
    moment = dt.datetime(year, 1, 1, tzinfo=dt.timezone.utc)
    previous = moment.astimezone(zone).utcoffset()
    while moment.year == year:
        moment += dt.timedelta(minutes=30)
        offset = moment.astimezone(zone).utcoffset()
        if offset != previous:
            changes.append((moment, previous, offset))
            previous = offset
    offsets = [moment.astimezone(zone).utcoffset()] + [c[2] for c in changes]
    standard = min(offsets) if changes else offsets[0]
    bias = -int(standard.total_seconds() // 60)
    if not changes:
        return TimeZone(bias=bias)
    rules: dict[str, Any] = {}
    for when, before, after in changes:
        local = (when + before).replace(tzinfo=None)  # the clock, still in the old offset
        weekday_count = (local.day - 1) // 7 + 1
        last = (local + dt.timedelta(days=7)).month != local.month
        cls, key, rule_bias = (
            (DaylightTime, "daylight", -int((after - standard).total_seconds() // 60))
            if after > standard
            else (StandardTime, "standard", 0)
        )
        rules[key] = cls(
            bias=rule_bias,
            time=local.time(),
            occurrence=5 if last else weekday_count,
            iso_month=local.month,
            weekday=local.isoweekday(),
        )
    return TimeZone(bias=bias, standard_time=rules.get("standard"), daylight_time=rules.get("daylight"))
