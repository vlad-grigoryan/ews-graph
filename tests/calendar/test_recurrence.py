"""Recurring series, occurrences, other calendars and meeting responses. Offline (MockTransport).

Graph behaviour encoded here was checked on a tenant on 11.11.2026 against the same series, calendars
and invitations handled through EWS by exchangelib (see the docstrings of ewsgraph.recurrence,
ewsgraph.items._series, ewsgraph.items._meeting, ewsgraph.items._responses and
ewsgraph.folders.calendar). The two recurrence blobs are real PidLidAppointmentRecur values from
that tenant.
"""

import base64
import datetime as dt

import pytest

from ewsgraph import (
    AcceptItem,
    Account,
    Body,
    CalendarItem,
    Configuration,
    DeclineItem,
    EWSDate,
    EWSDateTime,
    EWSTimeZone,
    HTMLBody,
    Message,
)
from ewsgraph.errors import (
    ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange,
    ErrorCalendarOccurrenceIsDeletedFromRecurrence,
    ErrorFolderNotFound,
    UnsupportedFeature,
)
from ewsgraph.fields import DAY, FRIDAY, LAST, MONDAY, WEDNESDAY, WEEK_DAY, WEEKEND_DAY
from ewsgraph.folders import Calendar
from ewsgraph.items import (
    MOVE_TO_DELETED_ITEMS,
    RECURRING_MASTER,
    SAVE_ONLY,
    SOFT_DELETE,
    MeetingCancellation,
    MeetingRequest,
    MeetingResponse,
)
from ewsgraph.items._series import parse_blob
from ewsgraph.recurrence import (
    AbsoluteMonthlyPattern,
    AbsoluteYearlyPattern,
    DailyPattern,
    DailyRegeneration,
    DeletedOccurrence,
    EndDatePattern,
    FirstOccurrence,
    LastOccurrence,
    NoEndPattern,
    NumberedPattern,
    Recurrence,
    RelativeMonthlyPattern,
    RelativeYearlyPattern,
    WeeklyPattern,
)
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
BASE = f"/users/{MAILBOX}"
UTC = EWSTimeZone("UTC")
BERLIN = EWSTimeZone("Europe/Berlin")

# Weekly Mon/Wed 10:00-10:30 Berlin, 6 times from 2026-11-23; the occurrence of 25.11 moved to
# 15:00 UTC (an exception), the one of 30.11 deleted.
WEEKLY_BLOB = (
    "BDAEMAsgAQAAAAAAAAABAAAAAAAAAAoAAAAiIAAABgAAAAEAAAACAAAAgPpZDaAWWg0BAAAAgPpZDUDvWQ1ASVoNBjAAAAkwAABYAgAAdgIA"
    "AAEAQP5ZDV7+WQ3Y/FkNAQAxADAAW2V3c2dyYXBoLXJlY10gRyB3ZWVrbHkgTW9uV2VkIHg2IEJlcmxpbiAobW92ZWQpAAAAAAQAAAAAAAEA"
    "AAAAAED+WQ1e/lkN2PxZDTAAWwBlAHcAcwBnAHIAYQBwAGgALQByAGUAYwBdACAARwAgAHcAZQBlAGsAbAB5ACAATQBvAG4AVwBlAGQAIAB4"
    "ADYAIABCAGUAcgBsAGkAbgAgACgAbQBvAHYAZQBkACkAAAAAAAAAAAA="
)
WEEKLY_RECURRENCE = {
    "pattern": {
        "type": "weekly",
        "interval": 1,
        "month": 0,
        "dayOfMonth": 0,
        "daysOfWeek": ["monday", "wednesday"],
        "firstDayOfWeek": "monday",
        "index": "first",
    },
    "range": {
        "type": "numbered",
        "startDate": "2026-11-23",
        "endDate": "0001-01-01",
        "recurrenceTimeZone": "W. Europe Standard Time",
        "numberOfOccurrences": 6,
    },
}
# Daily every 2 days 09:00 UTC from 2026-12-01, no end; the occurrence of 03.12 deleted.
DAILY_BLOB = "BDAEMAogAAAAAAAAAABACwAAAAAAACMgAAAKAAAAAAAAAAEAAACAJ1oNAAAAAEAcWg3fgOlaBjAAAAkwAAAcAgAAKwIAAAAAAAAAAAAAAAA="  # noqa: E501
DAILY_RECURRENCE = {
    "pattern": {
        "type": "daily",
        "interval": 2,
        "month": 0,
        "dayOfMonth": 0,
        "firstDayOfWeek": "sunday",
        "index": "first",
    },
    "range": {
        "type": "noEnd",
        "startDate": "2026-12-01",
        "endDate": "0001-01-01",
        "recurrenceTimeZone": "UTC",
        "numberOfOccurrences": 0,
    },
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


def t(*args, tz=UTC):
    return EWSDateTime(*args, tzinfo=tz)


def when(value):
    return {"dateTime": value, "timeZone": "UTC"}


def master_row(**extra):
    row = {
        "id": "m1",
        "changeKey": "ck",
        "subject": "Weekly",
        "type": "seriesMaster",
        "start": when("2026-11-23T09:00:00.0000000"),
        "end": when("2026-11-23T09:30:00.0000000"),
        "isAllDay": False,
        "recurrence": WEEKLY_RECURRENCE,
        "originalStart": None,
        "seriesMasterId": None,
        "attendees": [],
    }
    row.update(extra)
    return row


def instance(day, hour="09", kind="occurrence", original=None, master="m1"):
    return {
        "id": f"i-{day}",
        "changeKey": f"ck-{day}",
        "type": kind,
        "start": when(f"2026-{day}T{hour}:00:00.0000000"),
        "end": when(f"2026-{day}T{hour}:30:00.0000000"),
        "originalStart": f"2026-{original or day}T09:00:00Z",
        "seriesMasterId": master,
    }


def series_reply(blob=WEEKLY_BLOB, recurrence=WEEKLY_RECURRENCE):
    return {
        "id": "m1",
        "type": "seriesMaster",
        "recurrence": recurrence,
        "singleValueExtendedProperties": [{"id": "Binary ...", "value": blob}],
    }


def loaded_master(account, transport, **extra):
    transport.add({"value": [master_row(**extra)]})
    item = account.calendar.all()[0]
    transport.requests.clear()
    return item


# --- recurrence values ------------------------------------------------------------------------------


def test_str_and_repr_match_exchangelib():
    rec = Recurrence(
        pattern=WeeklyPattern(interval=1, weekdays=[MONDAY, WEDNESDAY]), start=EWSDate(2026, 11, 23), number=6
    )
    # as in exchangelib: first_day_of_week takes its default (Monday) on clean(), which save() runs
    assert str(rec).endswith(
        "where the first day of the week is None, Boundary: Starts on 2026-11-23 and occurs 6 time(s)"
    )
    rec.clean()
    assert str(rec) == (
        "Pattern: Occurs on weekdays Monday, Wednesday of every 1 week(s) where the first day of the week is "
        "Monday, Boundary: Starts on 2026-11-23 and occurs 6 time(s)"
    )
    assert repr(RelativeMonthlyPattern(interval=1, weekday=2, week_number=2)) == (
        "RelativeMonthlyPattern(interval=1, weekday='Tuesday', week_number='Second')"
    )
    assert repr(EndDatePattern(start=EWSDate(2026, 12, 8), end=EWSDate(2027, 3, 31))) == (
        "EndDatePattern(start=EWSDate(2026, 12, 8), end=EWSDate(2027, 3, 31))"
    )
    assert str(AbsoluteYearlyPattern(day_of_month=24, month=12)) == "Occurs on day 24 of December"
    assert str(DailyPattern(interval=2)) == "Occurs every 2 day(s)"
    assert str(NoEndPattern(start=EWSDate(2026, 12, 1))) == "Starts on 2026-12-01"


def test_boundary_shortcuts_and_clean_as_in_exchangelib():
    assert isinstance(
        Recurrence(pattern=DailyPattern(interval=1), start=EWSDate(2026, 1, 1)).boundary, NoEndPattern
    )
    assert isinstance(
        Recurrence(
            pattern=DailyPattern(interval=1), start=EWSDate(2026, 1, 1), end=EWSDate(2026, 2, 1)
        ).boundary,
        EndDatePattern,
    )
    with pytest.raises(ValueError, match="Unsupported 'start', 'end', 'number' combination"):
        Recurrence(pattern=DailyPattern(interval=1), end=EWSDate(2026, 2, 1), number=3)
    pattern = WeeklyPattern(interval=1, weekdays=[WEDNESDAY, MONDAY])
    pattern.clean()
    assert (pattern.weekdays, pattern.first_day_of_week) == ([3, 1], 1)
    assert pattern == WeeklyPattern(interval=1, weekdays=[3, 1], first_day_of_week=1)
    with pytest.raises(ValueError, match="must be one of"):
        WeeklyPattern(interval=1, weekdays=["Moonday"]).clean()
    with pytest.raises(ValueError, match="greater than 1"):
        DailyPattern(interval=0).clean()


def test_patterns_to_graph():
    start = EWSDate(2027, 1, 1)
    cases = [
        (DailyPattern(interval=2), {"type": "daily", "interval": 2}),
        (
            WeeklyPattern(interval=1, weekdays=[MONDAY, WEDNESDAY]),
            {
                "type": "weekly",
                "interval": 1,
                "daysOfWeek": ["monday", "wednesday"],
                "firstDayOfWeek": "monday",
            },
        ),
        (
            AbsoluteMonthlyPattern(interval=1, day_of_month=31),
            {"type": "absoluteMonthly", "interval": 1, "dayOfMonth": 31},
        ),
        (
            RelativeMonthlyPattern(interval=1, weekday=WEEK_DAY, week_number=1),
            {
                "type": "relativeMonthly",
                "interval": 1,
                "index": "first",
                "daysOfWeek": ["monday", "tuesday", "wednesday", "thursday", "friday"],
            },
        ),
        (
            RelativeMonthlyPattern(interval=2, weekday=WEEKEND_DAY, week_number=LAST),
            {"type": "relativeMonthly", "interval": 2, "index": "last", "daysOfWeek": ["saturday", "sunday"]},
        ),
        (
            AbsoluteYearlyPattern(day_of_month=24, month=12),
            {"type": "absoluteYearly", "interval": 1, "month": 12, "dayOfMonth": 24},
        ),
        (
            RelativeYearlyPattern(weekday=DAY, week_number=LAST, month=3),
            {
                "type": "relativeYearly",
                "interval": 1,
                "month": 3,
                "index": "last",
                "daysOfWeek": ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"],
            },
        ),
    ]
    from ewsgraph.recurrence import from_graph, to_graph

    for pattern, expected in cases:
        rec = Recurrence(pattern=pattern, start=start, number=4)
        data = to_graph(rec)
        assert data == {
            "pattern": expected,
            "range": {"type": "numbered", "startDate": "2027-01-01", "numberOfOccurrences": 4},
        }
        assert from_graph(data) == rec  # read back with the integers exchangelib holds


def test_ranges_to_graph_and_regeneration_is_refused():
    from ewsgraph.recurrence import to_graph

    weekly = WeeklyPattern(interval=1, weekdays=[FRIDAY])
    assert to_graph(Recurrence(pattern=weekly, start=EWSDate(2027, 3, 19)))["range"] == {
        "type": "noEnd",
        "startDate": "2027-03-19",
    }
    assert to_graph(Recurrence(pattern=weekly, start=dt.datetime(2027, 3, 19, 10), end=EWSDate(2027, 4, 9)))[
        "range"
    ] == {"type": "endDate", "startDate": "2027-03-19", "endDate": "2027-04-09"}
    with pytest.raises(ValueError, match="task recurrences"):
        to_graph(Recurrence(pattern=DailyRegeneration(interval=1), start=EWSDate(2027, 1, 1)))


# --- CalendarItem fields --------------------------------------------------------------------------


def test_save_sends_the_recurrence_in_the_start_time_zone(account, transport):
    transport.add({"id": "m1", "changeKey": "ck"}, status=201)
    item = CalendarItem(
        account=account,
        folder=account.calendar,
        subject="Standup",
        start=t(2026, 11, 23, 10, tz=BERLIN),
        end=t(2026, 11, 23, 10, 30, tz=BERLIN),
        recurrence=Recurrence(
            pattern=WeeklyPattern(interval=1, weekdays=[MONDAY, WEDNESDAY]),
            start=EWSDate(2026, 11, 23),
            number=6,
        ),
    )
    item.save()
    body = transport.requests[0].json
    assert body["start"] == {"dateTime": "2026-11-23T10:00:00", "timeZone": "Europe/Berlin"}
    assert body["recurrence"]["pattern"]["daysOfWeek"] == ["monday", "wednesday"]
    assert body["recurrence"]["range"] == {
        "type": "numbered",
        "startDate": "2026-11-23",
        "numberOfOccurrences": 6,
    }
    assert item.recurrence.pattern.weekdays == [1, 3]  # cleaned on save, as in exchangelib


def test_master_and_occurrence_fields_read_as_ews_returns_them(account, transport):
    transport.add({"value": [master_row(), instance("11-23"), instance("11-25", "15", "exception")]})
    master, occurrence, exception = account.calendar.view(t(2026, 11, 20), t(2026, 12, 1))
    assert "recurrence" in transport.requests[0].params["$select"]
    assert "seriesMasterId" in transport.requests[0].params["$select"]
    assert (master.type, master.is_recurring, master.recurrence_id, master.original_start) == (
        RECURRING_MASTER,
        False,
        None,
        None,
    )
    assert isinstance(master.recurrence.boundary, NumberedPattern)
    assert master.recurrence.pattern == WeeklyPattern(interval=1, weekdays=[1, 3], first_day_of_week=1)
    assert (occurrence.type, occurrence.is_recurring, occurrence.recurrence) == ("Occurrence", True, None)
    assert occurrence.recurrence_id == occurrence.original_start == t(2026, 11, 23, 9)
    assert (exception.type, exception.start, exception.original_start) == (
        "Exception",
        t(2026, 11, 25, 15),
        t(2026, 11, 25, 9),
    )
    assert occurrence.first_occurrence is None and transport.requests[1:] == []  # not a master: no request


def test_attendee_and_own_responses_are_read(account, transport):
    transport.add(
        {
            "value": [
                master_row(
                    type="singleInstance",
                    recurrence=None,
                    responseStatus={"response": "tentativelyAccepted", "time": "2026-11-11T10:00:00Z"},
                    attendees=[
                        {
                            "type": "required",
                            "emailAddress": {"address": "a@example.com"},
                            "status": {"response": "accepted", "time": "2026-11-11T09:00:00Z"},
                        },
                        {
                            "type": "optional",
                            "emailAddress": {"address": "b@example.com"},
                            "status": {"response": "none", "time": "0001-01-01T00:00:00Z"},
                        },
                    ],
                )
            ]
        }
    )
    item = account.calendar.all()[0]
    assert item.my_response_type == "Tentative"
    assert (item.required_attendees[0].response_type, item.required_attendees[0].last_response_time) == (
        "Accept",
        t(2026, 11, 11, 9),
    )
    assert (item.optional_attendees[0].response_type, item.optional_attendees[0].last_response_time) == (
        "Unknown",
        None,
    )


# --- occurrences of a master --------------------------------------------------------------------------


def test_blob_parsing():
    blob = parse_blob(base64.b64decode(WEEKLY_BLOB))
    assert (blob.end_type, blob.start_offset, blob.end_offset) == (0x2022, 600, 630)
    assert blob.deleted == [224000640, 224007840] and blob.modified == [224000640]
    assert blob.deleted_only == [224007840]  # the 25th was modified, not deleted
    daily = parse_blob(base64.b64decode(DAILY_BLOB))
    assert not daily.has_end and daily.deleted_only == [224012160]


def test_deleted_occurrences_come_from_the_blob(account, transport):
    master = loaded_master(account, transport)
    transport.add(series_reply())
    assert master.deleted_occurrences == [DeletedOccurrence(start=t(2026, 11, 30, 9))]  # 10:00 Berlin
    request = transport.requests[0]
    assert request.path == f"{BASE}/events/m1"
    assert "0x8216" in request.params["$expand"]
    assert master.deleted_occurrences == [DeletedOccurrence(start=t(2026, 11, 30, 9))]
    assert len(transport.requests) == 1  # read once per item


def test_modified_first_and_last_occurrences(account, transport):
    master = loaded_master(account, transport)
    transport.add(series_reply())
    transport.add({"value": [instance("11-25", "15", "exception"), instance("12-02")]})
    (modified,) = master.modified_occurrences
    assert (modified.id, modified.start, modified.original_start) == (
        "i-11-25",
        t(2026, 11, 25, 15),
        t(2026, 11, 25, 9),
    )
    window = transport.requests[1].params
    assert (window["startDateTime"], window["endDateTime"]) == (
        "2026-11-23T23:00:00Z",
        "2026-11-26T23:00:00Z",
    )
    transport.add({"value": [instance("11-23")]})
    first = master.first_occurrence
    assert isinstance(first, FirstOccurrence) and first.start == t(2026, 11, 23, 9)
    assert transport.requests[2].params["$orderby"] == "start/dateTime"
    assert transport.requests[2].params["$top"] == "1"
    transport.add({"value": [instance("12-09")]})
    last = master.last_occurrence
    assert isinstance(last, LastOccurrence) and last.start == t(2026, 12, 9, 9)
    params = transport.requests[3].params
    assert params["$orderby"] == "start/dateTime desc"
    assert params["endDateTime"] == "2026-12-09T23:00:00Z"  # the day after the blob's end date, Berlin


def test_a_series_without_end_has_no_last_occurrence(account, transport):
    master = loaded_master(account, transport, recurrence=DAILY_RECURRENCE)
    transport.add(series_reply(DAILY_BLOB, DAILY_RECURRENCE))
    assert master.last_occurrence is None
    assert master.modified_occurrences is None  # nothing modified: no instances request
    assert len(transport.requests) == 1


def test_occurrence_index_counts_deleted_occurrences(account, transport):
    master = loaded_master(account, transport)
    rows = [
        instance("11-23"),
        instance("11-25", "15", "exception"),
        instance("12-02"),
        instance("12-07"),
        instance("12-09"),
    ]
    third = master.occurrence(3)
    assert third.id is None and transport.requests == []  # nothing fetched, as in exchangelib
    transport.add(series_reply()).add({"value": rows})
    with pytest.raises(ErrorCalendarOccurrenceIsDeletedFromRecurrence, match="Occurrence 3"):
        third.refresh()
    fourth = master.occurrence(4)
    transport.add(series_reply()).add({"value": rows}).add(instance("12-02"))
    fourth.refresh()
    assert (fourth.id, fourth.start) == ("i/12/02", t(2026, 12, 2, 9))  # Graph's "i-12-02", in EWS's form
    seventh = master.occurrence(7)
    transport.add(series_reply()).add({"value": rows})
    with pytest.raises(ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange, match="6 occurrences"):
        seventh.delete()


def test_recurring_master_uses_series_master_id(account, transport):
    transport.add({"value": [instance("11-23")]})
    occurrence = account.calendar.all()[0]
    master = occurrence.recurring_master()
    assert (master.id, master.subject) == ("m1", None)  # nothing fetched until refresh()
    single = CalendarItem(account=account, id="s1")
    transport.add({"seriesMasterId": None})
    with pytest.raises(ValueError, match="occurrence or exception"):
        single.recurring_master()


# --- other calendars --------------------------------------------------------------------------------


CALENDARS = {
    "value": [
        {"id": "c0", "name": "Calendar", "isDefaultCalendar": True, "owner": {"address": MAILBOX}},
        {"id": "c1", "name": "Holidays", "isDefaultCalendar": False, "owner": {"address": "ME@example.com"}},
        {"id": "c2", "name": "Boss", "isDefaultCalendar": False, "owner": {"address": "boss@example.com"}},
    ]
}


def test_children_are_the_own_calendars_other_than_the_default(account, transport):
    transport.add(CALENDARS)
    children = list(account.calendar.children)
    assert [c.name for c in children] == ["Holidays"]
    assert transport.requests[0].path == f"{BASE}/calendars"
    holidays = children[0]
    assert (holidays.id, holidays.parent, holidays.folder_class) == (
        "c1",
        account.calendar,
        "IPF.Appointment",
    )
    assert list(holidays.children) == []
    transport.add({"value": []})
    list(holidays.view(t(2026, 12, 1), t(2026, 12, 31)))
    assert transport.requests[-1].path == f"{BASE}/calendars/c1/calendarView"


def test_slash_finds_a_calendar_by_name_case_insensitively(account, transport):
    transport.add(CALENDARS)
    assert (account.calendar / "holidays").id == "c1"
    transport.add(CALENDARS)
    with pytest.raises(ErrorFolderNotFound):
        account.calendar / "Boss"  # another mailbox's calendar, shared: not a child folder
    assert account.calendar / ".." is account.root


def test_create_rename_delete_a_calendar(account, transport):
    cal = Calendar(parent=account.calendar, name="Team")
    transport.add({"id": "c9", "name": "Team"}, status=201)
    cal.save()
    assert (transport.requests[0].method, transport.requests[0].path, transport.requests[0].json) == (
        "POST",
        f"{BASE}/calendars",
        {"name": "Team"},
    )
    transport.add({"id": "x"}, status=201)
    CalendarItem(
        account=account, folder=cal, subject="In Team", start=t(2026, 12, 1, 9), end=t(2026, 12, 1, 10)
    ).save()
    assert transport.requests[1].path == f"{BASE}/calendars/c9/events"
    cal.name = "Team 2"
    transport.add({"id": "c9", "name": "Team 2"})
    cal.save()
    assert (transport.requests[2].method, transport.requests[2].json) == ("PATCH", {"name": "Team 2"})
    cal.save()
    assert len(transport.requests) == 3  # nothing changed
    transport.add(None, status=204)
    cal.delete()  # HARD_DELETE: Graph's DELETE would leave the calendar under Deleted Items
    assert (transport.requests[3].method, transport.requests[3].path) == (
        "POST", f"{BASE}/calendars/c9/permanentDelete"
    )
    assert cal.id is None
    other = Calendar(account, "c8")
    transport.add(None, status=204)
    other.delete(delete_type=MOVE_TO_DELETED_ITEMS)
    assert (transport.requests[4].method, transport.requests[4].path) == ("DELETE", f"{BASE}/calendars/c8")
    with pytest.raises(UnsupportedFeature, match="SOFT_DELETE"):
        Calendar(account, "c7").delete(delete_type=SOFT_DELETE)
    with pytest.raises(ValueError, match="delete_type"):
        Calendar(account, "c7").delete(delete_type="Shred")
    with pytest.raises(UnsupportedFeature, match="default calendar"):
        account.calendar.delete()
    with pytest.raises(UnsupportedFeature, match="under another calendar"):
        Calendar(parent=Calendar(account, "c1"), name="Nested").save()


def test_events_cannot_move_between_calendars(account, transport):
    item = CalendarItem(account=account, id="e1")
    with pytest.raises(UnsupportedFeature, match="cannot move an event"):
        item.move(account.calendar)


# --- meeting messages and responses -------------------------------------------------------------------


def test_meeting_messages_get_exchangelibs_classes(account, transport):
    transport.add(
        {
            "value": [
                {"@odata.type": "#microsoft.graph.eventMessageRequest", "id": "r1", "subject": "Invite"},
                {
                    "@odata.type": "#microsoft.graph.eventMessageResponse",
                    "id": "r2",
                    "subject": "Accepted: Invite",
                },
                {"@odata.type": "#microsoft.graph.eventMessage", "id": "r3", "subject": "Canceled: Invite"},
                {"@odata.type": "#microsoft.graph.message", "id": "r4", "subject": "Mail"},
                {"id": "r5", "subject": "Mail"},
            ]
        }
    )
    items = list(account.inbox.all())
    assert [type(i) for i in items] == [
        MeetingRequest,
        MeetingResponse,
        MeetingCancellation,
        Message,
        Message,
    ]
    assert not isinstance(items[0], Message)  # as in exchangelib
    assert items[0].subject == "Invite"


def test_meeting_request_accept_answers_the_event_and_moves_the_request(account, transport):
    transport.add({"value": [{"@odata.type": "#microsoft.graph.eventMessageRequest", "id": "r1"}]})
    request = account.inbox.all()[0]
    transport.requests.clear()
    transport.add({"id": "r1", "event": {"id": "e1"}})
    transport.add(None, status=202)
    transport.add({"id": "r1-moved"}, status=201)
    assert request.accept(body=Body("Yes")) is True
    get, post, move = transport.requests
    assert get.params["$expand"] == "microsoft.graph.eventMessage/event($select=id)"
    assert (post.path, post.json) == (f"{BASE}/events/e1/accept", {"comment": "Yes", "sendResponse": True})
    assert (move.path, move.json) == (f"{BASE}/messages/r1/move", {"destinationId": "deleteditems"})
    assert request.id == "r1/moved"  # Graph's "r1-moved", in EWS's form


def test_reply_classes_take_an_event_or_a_meeting_request(account, transport):
    transport.add({"id": "e1"}).add(None, status=202)
    assert AcceptItem(account=account, reference_item_id=("e1", "ck")).send() is True
    assert transport.requests[-1].path == f"{BASE}/events/e1/accept"
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "Not found"}}, status=404)
    transport.add({"id": "r1", "event": {"id": "e2"}}).add(None, status=202).add({"id": "r1b"}, status=201)
    assert DeclineItem(account=account, reference_item_id="r1").send(SAVE_ONLY) is True
    decline = transport.requests[-2]
    assert (decline.path, decline.json) == (
        f"{BASE}/events/e2/decline",
        {"sendResponse": False},
    )


def test_response_options_graph_cannot_send_are_refused_before_any_request(account, transport):
    item = CalendarItem(account=account, id="e1")
    with pytest.raises(UnsupportedFeature, match="plain text"):
        item.accept(body=HTMLBody("<b>Yes</b>"))
    with pytest.raises(UnsupportedFeature, match="SAVE_ONLY and a body"):  # Graph: HTTP 400
        item.decline(message_disposition=SAVE_ONLY, body=Body("No"))
    with pytest.raises(UnsupportedFeature, match="to_recipients"):
        item.accept(to_recipients=["x@example.com"])
    with pytest.raises(UnsupportedFeature, match="proposed time"):
        item.accept(proposed_start=t(2026, 12, 1, 9), proposed_end=t(2026, 12, 1, 10))
    from ewsgraph.items._responses import respond

    with pytest.raises(UnsupportedFeature, match="SAVE_ONLY"):
        respond(account, "e1", "cancel", SAVE_ONLY, {})
    assert transport.requests == []


def test_tentative_with_a_proposed_time(account, transport):
    transport.add(None, status=202)
    CalendarItem(account=account, id="e1").tentatively_accept(
        body=Body("Later?"), proposed_start=t(2026, 12, 2, 14), proposed_end=t(2026, 12, 2, 14, 30)
    )
    assert transport.requests[0].json == {
        "comment": "Later?",
        "sendResponse": True,
        "proposedNewTime": {
            "start": {"dateTime": "2026-12-02T14:00:00", "timeZone": "UTC"},
            "end": {"dateTime": "2026-12-02T14:30:00", "timeZone": "UTC"},
        },
    }
