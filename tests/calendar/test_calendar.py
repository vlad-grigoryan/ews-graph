"""account.calendar, view() and CalendarItem save/delete. Offline (MockTransport).

The Graph behaviour these tests encode was checked on a tenant on 11.11.2026 (see the docstrings of
ewsgraph.folders.calendar and ewsgraph.items._calendar).
"""

import datetime as dt

import pytest

from ewsgraph import Account, Attendee, Body, CalendarItem, Configuration, EWSDate, EWSDateTime, Mailbox
from ewsgraph.errors import MissingPermission, TransportError, UnsupportedFeature, UnsupportedField
from ewsgraph.items import SEND_ONLY_TO_CHANGED, SEND_TO_ALL_AND_SAVE_COPY, SEND_TO_NONE
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
BASE = f"/users/{MAILBOX}"
UTC = dt.timezone.utc
START = EWSDateTime(2026, 11, 20, 17, 0, tzinfo=UTC)
END = EWSDateTime(2026, 11, 20, 18, 0, tzinfo=UTC)


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


def event(**extra):
    data = {
        "id": "ev1",
        "changeKey": "ck1",
        "subject": "Planning",
        "start": {"dateTime": "2026-11-20T17:00:00.0000000", "timeZone": "UTC"},
        "end": {"dateTime": "2026-11-20T18:00:00.0000000", "timeZone": "UTC"},
        "isAllDay": False,
        "organizer": {"emailAddress": {"address": MAILBOX}},
        "attendees": [],
        "categories": [],
    }
    data.update(extra)
    return data


MEETING = {"attendees": [{"type": "required", "emailAddress": {"address": "guest@example.com"}}]}


def loaded(account, transport, **extra):
    transport.add({"value": [event(**extra)]})
    item = account.calendar.all()[0]
    transport.requests.clear()
    return item


# --- reading ----------------------------------------------------------------------------------------


def test_calendar_queries_go_to_the_default_calendar(account, transport):
    transport.add({"value": [event()]})
    items = list(account.calendar.all())
    request = transport.requests[0]
    assert (request.method, request.path) == ("GET", f"{BASE}/calendar/events")
    assert "conversationId" not in request.params["$select"]  # Graph events have none: HTTP 400
    assert items[0].start == START and items[0].start.tzinfo is not None
    with pytest.raises(UnsupportedField):
        CalendarItem.get_field("conversation_id")


def test_filter_on_start_and_end_compares_utc_times(account, transport):
    transport.add({"value": []})
    pst = dt.timezone(dt.timedelta(hours=-8))
    list(account.calendar.filter(start__lt=dt.datetime(2026, 11, 21, tzinfo=pst), end__gt=START))
    assert transport.requests[0].params["$filter"] == (
        "start/dateTime lt '2026-11-21T08:00:00' and end/dateTime gt '2026-11-20T17:00:00'"
    )


def test_order_by_start_needs_no_matching_filter(account, transport):
    transport.add({"value": []})
    list(account.calendar.filter(subject__startswith="Plan").order_by("-start"))
    params = transport.requests[0].params
    assert params["$orderby"] == "start/dateTime desc" and params["$filter"] == "startswith(subject,'Plan')"


def test_view_expands_a_time_range(account, transport):
    transport.add({"value": [event()]})
    pst = dt.timezone(dt.timedelta(hours=-8))
    items = list(
        account.calendar.view(dt.datetime(2026, 11, 20, tzinfo=pst), END, max_items=5).only("subject")
    )
    request = transport.requests[0]
    assert request.path == f"{BASE}/calendar/calendarView"
    assert request.params["startDateTime"] == "2026-11-20T08:00:00Z"
    assert request.params["endDateTime"] == "2026-11-20T18:00:00Z"
    assert request.params["$top"] == "5" and request.params["$select"] == "subject,changeKey"
    assert items[0].subject == "Planning"


@pytest.mark.parametrize(
    "start, end", [(dt.datetime(2026, 11, 20), END), (END, START), (dt.date(2026, 1, 1), END)]
)
def test_view_needs_aware_ordered_datetimes(account, start, end):
    with pytest.raises(ValueError):
        account.calendar.view(start, end)


def test_all_day_events_read_as_dates_with_an_inclusive_end(account, transport):
    item = loaded(
        account,
        transport,
        isAllDay=True,
        start={"dateTime": "2026-11-21T00:00:00.0000000", "timeZone": "UTC"},
        end={"dateTime": "2026-11-22T00:00:00.0000000", "timeZone": "UTC"},
    )
    # what exchangelib 5.6 returns for the same event (tenant, 11.11.2026)
    assert (item.start, item.end) == (EWSDate(2026, 11, 21), EWSDate(2026, 11, 21))
    assert type(item.start) is EWSDate and type(item.end) is EWSDate


def test_calendar_folder_data(account, transport):
    transport.add({"id": "cal-id", "name": "Calendar"})
    assert (account.calendar.name, account.calendar.id, str(account.calendar)) == (
        "Calendar",
        "cal-id",
        "Calendar (Calendar)",
    )
    assert transport.requests[0].path == f"{BASE}/calendar" and len(transport.requests) == 1


# --- creating ---------------------------------------------------------------------------------------


def test_save_creates_the_event_with_a_transaction_id(account, transport):
    transport.add({"id": "new", "changeKey": "ck"}, status=201)
    item = CalendarItem(
        account=account, folder=account.calendar, subject="Lunch", start=START, end=END, body=Body("Noon?")
    )
    assert item.save() is item
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", f"{BASE}/calendar/events")
    assert request.json["start"] == {"dateTime": "2026-11-20T17:00:00", "timeZone": "UTC"}
    assert request.json["subject"] == "Lunch" and request.json["transactionId"]
    assert (item.id, item.changekey) == ("new", "ck")


def test_an_unknown_outcome_reuses_the_transaction_id(account, transport):
    lost = TransportError("read timeout")
    lost.outcome_unknown = True
    transport.add_error(lost).add({"id": "new"}, status=201)
    item = CalendarItem(account=account, subject="Lunch", start=START, end=END)
    with pytest.raises(TransportError, match="transactionId"):
        item.save()
    item.save()
    first, second = (r.json["transactionId"] for r in transport.requests)
    assert first == second


def test_all_day_dates_are_written_as_utc_midnights(account, transport):
    transport.add({"id": "new"}, status=201)
    CalendarItem(
        account=account,
        subject="Off",
        is_all_day=True,
        start=EWSDate(2026, 11, 21),
        end=EWSDate(2026, 11, 21),
    ).save()
    body = transport.requests[0].json
    assert body["start"] == {"dateTime": "2026-11-21T00:00:00", "timeZone": "UTC"}
    assert body["end"] == {"dateTime": "2026-11-22T00:00:00", "timeZone": "UTC"} and body["isAllDay"] is True


def test_all_day_datetimes_are_rounded_like_ews(account, transport):
    transport.add({"id": "new"}, status=201)
    CalendarItem(
        account=account,
        subject="Off",
        is_all_day=True,
        start=EWSDateTime(2026, 11, 21, 9, tzinfo=UTC),
        end=EWSDateTime(2026, 11, 23, tzinfo=UTC),
    ).save()
    body = transport.requests[0].json
    assert (
        body["start"]["dateTime"] == "2026-11-21T00:00:00"
        and body["end"]["dateTime"] == "2026-11-23T00:00:00"
    )


def test_start_and_end_are_required(account, transport):
    with pytest.raises(ValueError, match="'start' and 'end'"):
        CalendarItem(account=account, subject="x", start=START).save()
    assert transport.requests == []


def test_attendees_need_an_explicit_send_option(account, transport):
    item = CalendarItem(
        account=account,
        subject="Sync",
        start=START,
        end=END,
        required_attendees=[Attendee(Mailbox(email_address="guest@example.com"))],
    )
    with pytest.raises(UnsupportedFeature, match=r"would send invitations.*SEND_TO_ALL_AND_SAVE_COPY"):
        item.save()
    assert transport.requests == []
    transport.add({"id": "new"}, status=201)
    item.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert transport.requests[0].json["attendees"][0]["emailAddress"]["address"] == "guest@example.com"


def test_save_options_are_checked(account):
    item = CalendarItem(account=account, subject="x", start=START, end=END)
    with pytest.raises(UnsupportedFeature, match="conflict_resolution"):
        item.save(conflict_resolution="NeverOverwrite")
    with pytest.raises(ValueError, match="send_meeting_invitations"):
        item.save(send_meeting_invitations="Loudly")


# --- updating ---------------------------------------------------------------------------------------


def test_an_appointment_update_patches_only_changed_fields(account, transport):
    item = loaded(account, transport)
    item.subject = "Planning v2"
    transport.add({"changeKey": "ck2"})
    item.save()
    assert len(transport.requests) == 1  # attendees loaded and empty: no meeting, nothing to check
    request = transport.requests[0]
    assert (request.method, request.path, request.json) == (
        "PATCH",
        f"{BASE}/events/ev1",
        {"subject": "Planning v2"},
    )
    assert item.changekey == "ck2"
    item.save()  # nothing changed since: no request
    assert len(transport.requests) == 1


def test_personal_fields_of_a_meeting_change_without_mail(account, transport):
    item = loaded(account, transport, **MEETING)
    item.categories = ["Blue category"]
    item.reminder_minutes_before_start = 30
    transport.add({})
    item.save()
    assert [r.method for r in transport.requests] == ["PATCH"]


def test_an_organizer_meeting_update_needs_an_explicit_send_option(account, transport):
    item = loaded(account, transport, **MEETING)
    item.subject = "Moved"
    transport.add({"isOrganizer": True, **MEETING})
    with pytest.raises(UnsupportedFeature, match=r"would send a meeting update.*subject"):
        item.save()
    assert [r.method for r in transport.requests] == ["GET"]
    transport.add({"isOrganizer": True, **MEETING}).add({})
    with pytest.raises(UnsupportedFeature, match="not only the changed ones"):
        item.save(send_meeting_invitations=SEND_ONLY_TO_CHANGED)
    transport.requests.clear()
    transport.add({})
    item.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert [r.method for r in transport.requests] == ["PATCH"]


def test_an_attendee_copy_updates_without_a_send_option(account, transport):
    item = loaded(account, transport, organizer={"emailAddress": {"address": "boss@example.com"}}, **MEETING)
    item.subject = "My notes"
    transport.add({"isOrganizer": False, **MEETING}).add({})
    item.save(send_meeting_invitations=SEND_TO_NONE)
    assert [r.method for r in transport.requests] == ["GET", "PATCH"]


def test_adding_attendees_to_an_appointment_is_a_meeting_update(account, transport):
    item = loaded(account, transport)
    item.required_attendees = [Attendee(Mailbox(email_address="guest@example.com"))]
    transport.add({"isOrganizer": True, "attendees": []})
    with pytest.raises(UnsupportedFeature, match="meeting update"):
        item.save()
    transport.requests.clear()
    transport.add({})
    item.save(send_meeting_invitations=SEND_ONLY_TO_CHANGED)  # only attendees changed: Graph mails them only
    assert [r.method for r in transport.requests] == ["PATCH"]
    assert transport.requests[0].json["attendees"][0]["type"] == "required"


# --- deleting ---------------------------------------------------------------------------------------


def test_delete_purges_and_move_to_trash_deletes(account, transport):
    item = loaded(account, transport)
    transport.add(status=204)
    item.delete()
    assert (transport.requests[-1].method, transport.requests[-1].path) == (
        "POST",
        f"{BASE}/events/ev1/permanentDelete",
    )
    assert item.id is None and item.folder is None
    item = loaded(account, transport)
    transport.add(status=204)
    item.move_to_trash()
    assert (transport.requests[-1].method, transport.requests[-1].path) == ("DELETE", f"{BASE}/events/ev1")
    assert item.folder is account.trash
    with pytest.raises(UnsupportedFeature, match="no soft delete"):
        loaded(account, transport).soft_delete()


def test_deleting_an_organized_meeting_needs_an_explicit_send_option(account, transport):
    item = loaded(account, transport, **MEETING)
    transport.add({"isOrganizer": True, **MEETING})
    with pytest.raises(
        UnsupportedFeature, match=r"would send cancellations.*delete\(send_meeting_cancellations"
    ):
        item.delete()
    assert item.id == "ev1"
    transport.add(status=204)
    item.move_to_trash(send_meeting_cancellations=SEND_TO_ALL_AND_SAVE_COPY)
    assert transport.requests[-1].method == "DELETE" and item.id is None


def test_an_item_without_id_cannot_be_deleted(account):
    with pytest.raises(ValueError, match="save\\(\\) it first"):
        CalendarItem(account=account).delete()


# --- the rest ---------------------------------------------------------------------------------------


def test_refresh_reloads_the_event(account, transport):
    item = loaded(account, transport)
    transport.add(event(subject="Renamed elsewhere", changeKey="ck9"))
    assert item.refresh() is item
    assert (item.subject, item.changekey) == ("Renamed elsewhere", "ck9")
    assert transport.requests[0].path == f"{BASE}/events/ev1"


def test_meeting_responses_post_to_the_event(account, transport):
    item = loaded(account, transport, **MEETING)
    for name, action in (("accept", "accept"), ("tentatively_accept", "tentativelyAccept"),
                         ("decline", "decline"), ("cancel", "cancel")):
        transport.add(None, status=202)
        assert getattr(item, name)(body=Body("See you")) is True
        request = transport.requests[-1]
        assert (request.method, request.path) == ("POST", f"{BASE}/events/ev1/{action}")
        expected = {"comment": "See you"}
        if name != "cancel":
            expected["sendResponse"] = True
        assert request.json == expected


def test_a_missing_permission_is_named(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as exc:
        CalendarItem(account=account, subject="x", start=START, end=END).save()
    assert exc.value.required == ("Calendars.ReadWrite",)


# --- bodies (Graph sends every event body as HTML) --------------------------------------------------

CONVERTED = (
    '<html><head><meta name="Generator" content="Microsoft Exchange Server">\r\n<!-- converted from text -->'
    '</head><body><div class="PlainText">Line 1<br>\r\n'
    "Line&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 2</div></body></html>"
)


def test_a_text_body_is_read_exactly_on_first_access(account, transport):
    item = loaded(account, transport, body={"contentType": "html", "content": CONVERTED})
    assert transport.requests == []  # listing events fetches no text
    transport.add({"body": {"contentType": "text", "content": "Line 1\nLine\t2"}})
    assert item.body == "Line 1\nLine\t2" and type(item.body) is Body  # exchangelib's plain-text Body
    request = transport.requests[0]
    assert request.headers["Prefer"] == 'outlook.body-content-type="text"' and request.params == {
        "$select": "body"
    }
    assert len(transport.requests) == 1  # read once


def test_an_empty_text_body_is_none(account, transport):
    item = loaded(account, transport, body={"contentType": "html", "content": CONVERTED})
    transport.add({"body": {"contentType": "text", "content": ""}})
    assert item.body is None


def test_an_unread_text_body_is_not_fetched_or_sent_on_save(account, transport):
    item = loaded(account, transport, body={"contentType": "html", "content": CONVERTED})
    item.subject = "Renamed"
    transport.add({})
    item.save()
    assert [r.method for r in transport.requests] == ["PATCH"] and "body" not in transport.requests[0].json


def test_an_html_body_stays_html_without_a_request(account, transport):
    from ewsgraph import HTMLBody

    item = loaded(account, transport, body={"contentType": "html", "content": "<p>Hi <b>team</b></p>"})
    assert type(item.body) is HTMLBody and transport.requests == []


def test_no_location_is_none(account, transport):
    item = loaded(account, transport, location={"displayName": "", "locationType": "default"})
    assert item.location is None
