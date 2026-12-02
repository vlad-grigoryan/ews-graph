"""account.protocol.get_free_busy_info() on Graph's getSchedule. Offline (MockTransport).

The answers below are shaped like the tenant's (14.11.2026); exchangelib read the same mailbox over
EWS with the same merged string, times, busy types and details (ewsgraph._availability docstring).
"""

import datetime as dt
from zoneinfo import ZoneInfo

import pytest

from ewsgraph import Account, Configuration, EWSDateTime
from ewsgraph.errors import ErrorMailRecipientNotFound, MissingPermission
from ewsgraph.properties import CalendarEventDetails, DaylightTime, FreeBusyView, StandardTime, WorkingPeriod
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
BERLIN = ZoneInfo("Europe/Berlin")
START = EWSDateTime(2026, 12, 3, tzinfo=BERLIN)
END = EWSDateTime(2026, 12, 6, tzinfo=BERLIN)
ITEM = {
    "isPrivate": False,
    "status": "busy",
    "subject": "Series every 2 days",
    "location": "",
    "isMeeting": False,
    "isRecurring": True,
    "isException": False,
    "isReminderSet": True,
    "start": {"dateTime": "2026-12-05T10:00:00.0000000", "timeZone": "W. Europe Standard Time"},
    "end": {"dateTime": "2026-12-05T10:15:00.0000000", "timeZone": "W. Europe Standard Time"},
}
NOT_FOUND = {
    "scheduleId": "nobody@example.com",
    "scheduleItems": [],
    "error": {
        "message": "Unable to resolve e-mail address nobody@example.com to an Active Directory object.",
        "responseCode": "5009",
    },
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


def schedule(address=MAILBOX, items=(ITEM,), view="0000000000020000", **extra):
    return {"scheduleId": address, "availabilityView": view, "scheduleItems": list(items), **extra}


def test_one_request_in_the_zone_of_start(account, transport):
    transport.add({"value": [schedule(), NOT_FOUND]})
    views = list(
        account.protocol.get_free_busy_info(
            [(account, "Required", False), ("nobody@example.com", "Optional", True)],
            START,
            END,
            merged_free_busy_interval=60,
        )
    )
    (request,) = transport.requests
    assert (request.method, request.path) == ("POST", f"/users/{MAILBOX}/calendar/getSchedule")
    assert request.json == {
        "schedules": [MAILBOX, "nobody@example.com"],
        "startTime": {"dateTime": "2026-12-03T00:00:00", "timeZone": "W. Europe Standard Time"},
        "endTime": {"dateTime": "2026-12-06T00:00:00", "timeZone": "W. Europe Standard Time"},
        "availabilityViewInterval": 60,
    }
    assert request.headers["Prefer"] == 'outlook.timezone="W. Europe Standard Time"'
    assert request.idempotent is True
    view, missing = views
    assert isinstance(missing, ErrorMailRecipientNotFound) and "nobody@example.com" in str(missing)
    assert type(view) is FreeBusyView
    assert (view.view_type, view.merged) == ("DetailedMerged", "0000000000020000")
    (event,) = view.calendar_events
    assert event.start == EWSDateTime(2026, 12, 5, 10, tzinfo=BERLIN) and event.start.tzinfo is BERLIN
    assert event.end == EWSDateTime(2026, 12, 5, 10, 15, tzinfo=BERLIN)
    assert event.busy_type == "Busy"
    assert event.details == CalendarEventDetails(
        id=None,
        subject="Series every 2 days",
        location=None,
        is_meeting=False,
        is_recurring=True,
        is_exception=False,
        is_reminder_set=True,
        is_private=False,
    )
    assert view.working_hours is None and view.working_hours_timezone is None


@pytest.mark.parametrize(
    ("requested", "merged", "events", "details"),
    [
        ("MergedOnly", True, False, False),
        ("FreeBusy", False, True, False),
        ("FreeBusyMerged", True, True, False),
        ("Detailed", False, True, True),
        ("DetailedMerged", True, True, True),
    ],
)
def test_the_requested_view_decides_what_comes_back(account, transport, requested, merged, events, details):
    transport.add({"value": [schedule()]})
    (view,) = account.protocol.get_free_busy_info(
        [(account, "Required", False)], START, END, requested_view=requested
    )
    assert view.view_type == requested
    assert (view.merged is not None) == merged
    assert (view.calendar_events is not None) == events
    if events:
        assert (view.calendar_events[0].details is not None) == details


def test_busy_types_and_utc(account, transport):
    statuses = ["free", "tentative", "busy", "oof", "workingElsewhere", "unknown"]
    items = [
        {
            **ITEM,
            "status": s,
            "start": {"dateTime": "2026-12-05T09:00:00.0000000", "timeZone": "UTC"},
            "end": {"dateTime": "2026-12-05T09:30:00.0000000", "timeZone": "UTC"},
        }
        for s in statuses
    ]
    transport.add({"value": [schedule(items=items)]})
    start = EWSDateTime(2026, 12, 5, tzinfo=dt.timezone.utc)
    (view,) = account.protocol.get_free_busy_info(
        [(account, "Required", False)], start, start + dt.timedelta(days=1)
    )
    assert [e.busy_type for e in view.calendar_events] == [
        "Free",
        "Tentative",
        "Busy",
        "OOF",
        "WorkingElsewhere",
        "NoData",
    ]
    assert transport.requests[0].json["startTime"] == {"dateTime": "2026-12-05T00:00:00", "timeZone": "UTC"}
    assert view.calendar_events[0].start == start + dt.timedelta(hours=9)


def test_no_events_is_none(account, transport):
    transport.add({"value": [schedule(items=[], view="000")]})
    (view,) = account.protocol.get_free_busy_info([(account, "Required", False)], START, END)
    assert view.calendar_events is None and view.merged == "000"


def test_working_hours_and_their_zone(account, transport):
    hours = {
        "daysOfWeek": ["friday", "monday", "tuesday"],
        "startTime": "08:00:00.0000000",
        "endTime": "17:30:00.0000000",
        "timeZone": {"name": "W. Europe Standard Time"},
    }
    transport.add({"value": [schedule(workingHours=hours)]})
    (view,) = account.protocol.get_free_busy_info([(account, "Required", False)], START, END)
    assert view.working_hours == [
        WorkingPeriod(weekdays=[1, 2, 5], start=dt.time(8, 0), end=dt.time(17, 30))
    ]
    zone = view.working_hours_timezone
    assert zone.bias == -60
    assert zone.standard_time == StandardTime(
        bias=0, time=dt.time(3, 0), occurrence=5, iso_month=10, weekday=7
    )
    assert zone.daylight_time == DaylightTime(
        bias=-60, time=dt.time(2, 0), occurrence=5, iso_month=3, weekday=7
    )


def test_a_custom_working_hours_zone(account, transport):
    custom = {
        "@odata.type": "#microsoft.graph.customTimeZone",
        "bias": -120,
        "name": "Customized",
        "standardOffset": {
            "time": "04:00:00.0000000",
            "dayOccurrence": 5,
            "dayOfWeek": "sunday",
            "month": 10,
            "year": 0,
        },
        "daylightOffset": {
            "time": "03:00:00.0000000",
            "dayOccurrence": 5,
            "dayOfWeek": "friday",
            "month": 3,
            "year": 0,
            "daylightBias": -60,
        },
    }
    hours = {"daysOfWeek": ["monday"], "startTime": "09:00:00", "endTime": "18:00:00", "timeZone": custom}
    transport.add({"value": [schedule(workingHours=hours)]})
    (view,) = account.protocol.get_free_busy_info([(account, "Required", False)], START, END)
    zone = view.working_hours_timezone
    assert zone.bias == -120
    assert zone.daylight_time == DaylightTime(
        bias=-60, time=dt.time(3, 0), occurrence=5, iso_month=3, weekday=5
    )


def test_more_than_twenty_addresses_take_several_requests(account, transport):
    addresses = [f"u{n}@example.com" for n in range(25)]
    transport.add({"value": [schedule(a) for a in addresses[:20]]}).add(
        {"value": [schedule(a) for a in addresses[20:]]}
    )
    views = list(account.protocol.get_free_busy_info([(a, "Required", False) for a in addresses], START, END))
    assert len(views) == 25 and [len(r.json["schedules"]) for r in transport.requests] == [20, 5]


def test_bad_arguments_fail_before_any_request(account, transport):
    who = [(account, "Required", False)]
    for args, kwargs in (
        ((who, END, START), {}),
        ((who, START.replace(tzinfo=None), END), {}),
        ((who, START, END), {"merged_free_busy_interval": 2}),
        ((who, START, END), {"requested_view": "Everything"}),
        (([(account, "Boss", False)], START, END), {}),
    ):
        with pytest.raises(ValueError):
            list(account.protocol.get_free_busy_info(*args, **kwargs))
    assert transport.requests == []


def test_a_missing_permission_is_named(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        list(account.protocol.get_free_busy_info([(account, "Required", False)], START, END))
    assert info.value.required == ("Calendars.Read",)
