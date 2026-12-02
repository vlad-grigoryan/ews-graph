"""Account.bulk_*(), Account.fetch() and the QuerySet bulk methods on Graph's $batch. Offline.

What Graph does with $batch was checked on a tenant 14.11.2026 (ewsgraph._bulk docstring).
"""

import pytest

from ewsgraph import Account, CalendarItem, Configuration, Contact, Message, _bulk
from ewsgraph.attachments import FileAttachment
from ewsgraph.constants import HARD_DELETE, MOVE_TO_DELETED_ITEMS, SEND_ONLY, SOFT_DELETE
from ewsgraph.errors import (
    ErrorItemNotFound,
    MissingPermission,
    RateLimitError,
    TransportError,
    UnsupportedFeature,
)
from ewsgraph.fields import UTC, EWSDateTime
from ewsgraph.items import SEND_TO_ALL_AND_SAVE_COPY
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
BASE = f"/users/{MAILBOX}"
START = EWSDateTime(2026, 12, 10, 9, tzinfo=UTC)


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


@pytest.fixture(autouse=True)
def no_sleep(monkeypatch):
    waits = []
    monkeypatch.setattr(_bulk, "_sleep", waits.append)
    return waits


def answer(*items, shuffle=True):
    """A $batch answer; items are (status, body) or (status, body, headers), for ids 0, 1, ..."""
    responses = []
    for n, entry in enumerate(items):
        status, body, *rest = entry
        responses.append({"id": str(n), "status": status, "headers": rest[0] if rest else {}, "body": body})
    return {"responses": list(reversed(responses)) if shuffle else responses}  # Graph answers in any order


def subrequests(request):
    assert (request.method, request.path) == ("POST", "/$batch")
    return request.json["requests"]


def messages(account, *ids):
    return [Message(account=account, id=item_id, changekey="ck") for item_id in ids]


def not_found():
    return {
        "error": {"code": "ErrorItemNotFound", "message": "The specified object was not found in the store."}
    }


# --- bulk_delete --------------------------------------------------------------------------------


def test_bulk_delete_sends_one_batch_and_keeps_the_order(account, transport):
    transport.add(answer((204, None), (204, None), (404, not_found())))
    results = account.bulk_delete(messages(account, "M1", "M/2", "M3"))
    assert results[:2] == [True, True] and isinstance(results[2], ErrorItemNotFound)
    (request,) = transport.requests
    entries = subrequests(request)
    assert [e["id"] for e in entries] == ["0", "1", "2"]
    assert entries[1] == {"id": "1", "method": "POST", "url": f"{BASE}/messages/M-2/permanentDelete"}


@pytest.mark.parametrize(
    ("delete_type", "method", "suffix", "body"),
    [
        (HARD_DELETE, "POST", "/permanentDelete", None),
        (SOFT_DELETE, "DELETE", "", None),
        (MOVE_TO_DELETED_ITEMS, "POST", "/move", {"destinationId": "deleteditems"}),
    ],
)
def test_message_delete_types_match_the_single_item_ones(
    account, transport, delete_type, method, suffix, body
):
    transport.add(answer((204, None)))
    assert account.bulk_delete(messages(account, "M1"), delete_type=delete_type) == [True]
    (entry,) = subrequests(transport.requests[0])
    assert (entry["method"], entry["url"], entry.get("body")) == (method, f"{BASE}/messages/M1{suffix}", body)


def test_events_and_contacts_go_to_their_own_collections(account, transport):
    event = CalendarItem.from_graph({"id": "E1", "subject": "x", "attendees": []}, account=account)
    contact = Contact(account=account, id="C1")
    unknown = CalendarItem(account=account, id="E2")  # attendees not loaded: checked first
    transport.add(answer((200, {"isOrganizer": True, "attendees": []})))
    transport.add(answer((204, None), (204, None), (204, None)))
    results = account.bulk_delete([event, contact, unknown], delete_type=MOVE_TO_DELETED_ITEMS)
    assert subrequests(transport.requests[0]) == [
        {"id": "0", "method": "GET", "url": f"{BASE}/events/E2?$select=isOrganizer,attendees"}
    ]
    entries = subrequests(transport.requests[1])
    assert [(e["method"], e["url"]) for e in entries] == [
        ("DELETE", f"{BASE}/events/E1"),
        ("DELETE", f"{BASE}/contacts/C1"),
        ("DELETE", f"{BASE}/events/E2"),
    ]
    assert results == [True, True, True]


def test_soft_delete_of_an_event_is_refused_in_place(account, transport):
    event = CalendarItem.from_graph({"id": "E1", "subject": "x", "attendees": []}, account=account)
    transport.add(answer((204, None)))
    results = account.bulk_delete([event, *messages(account, "M1")], delete_type=SOFT_DELETE)
    assert isinstance(results[0], UnsupportedFeature) and results[1] is True
    assert len(subrequests(transport.requests[0])) == 1


def test_pairs_are_looked_up_as_messages_then_events(account, transport):
    transport.add(answer((200, {"id": "M1"}), (404, not_found())))  # GET /messages/{id}
    transport.add(answer((200, {"id": "E1", "isOrganizer": False, "attendees": []})))  # GET /events/{id}
    transport.add(answer((204, None), (204, None)))
    assert account.bulk_delete([("M1", "ck"), ("E1", "ck")]) == [True, True]
    lookups = [subrequests(r) for r in transport.requests[:2]]
    assert lookups[0][1]["url"] == f"{BASE}/messages/E1?$select=id"
    assert lookups[1][0]["url"] == f"{BASE}/events/E1?$select=id,isOrganizer,attendees"
    assert [e["url"] for e in subrequests(transport.requests[2])] == [
        f"{BASE}/messages/M1/permanentDelete",
        f"{BASE}/events/E1/permanentDelete",
    ]


def test_an_id_that_is_nothing_is_item_not_found(account, transport):
    for _ in range(3):
        transport.add(answer((404, not_found())))
    (result,) = account.bulk_delete([("X1", None)])
    assert isinstance(result, ErrorItemNotFound) and "X1" in str(result)


def test_an_organized_meeting_is_left_alone_without_the_send_option(account, transport):
    meeting = {"id": "E1", "isOrganizer": True, "attendees": [{"emailAddress": {"address": "guest@x.com"}}]}
    transport.add(answer((404, not_found()))).add(answer((200, meeting)))
    (result,) = account.bulk_delete([("E1", "ck")])
    assert isinstance(result, UnsupportedFeature) and "cancellations" in str(result)
    assert len(transport.requests) == 2  # no delete was sent
    transport.add(answer((404, not_found()))).add(answer((200, meeting))).add(answer((204, None)))
    assert account.bulk_delete([("E1", "ck")], send_meeting_cancellations=SEND_TO_ALL_AND_SAVE_COPY) == [True]


def test_a_missing_permission_is_named_in_place(account, transport):
    denied = {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
    transport.add(answer((403, denied)))
    (result,) = account.bulk_delete(messages(account, "M1"))
    assert isinstance(result, MissingPermission) and result.required == ("Mail.ReadWrite",)


# --- throttling and failures --------------------------------------------------------------------


def test_a_throttled_request_is_sent_again_after_its_retry_after(account, transport, no_sleep):
    transport.add(answer((204, None), (429, {"error": {"code": "TooManyRequests"}}, {"Retry-After": "3"})))
    transport.add(answer((204, None)))
    assert account.bulk_delete(messages(account, "M1", "M2")) == [True, True]
    assert no_sleep == [3.0]
    second = subrequests(transport.requests[1])
    assert [e["url"] for e in second] == [f"{BASE}/messages/M2/permanentDelete"]  # only the throttled one


def test_throttling_that_does_not_end_is_a_rate_limit_error(account, transport):
    for _ in range(_bulk.MAX_ROUNDS + 1):
        transport.add(answer((429, {"error": {"code": "TooManyRequests"}})))
    (result,) = account.bulk_delete(messages(account, "M1"))
    assert isinstance(result, RateLimitError)


def test_a_failed_write_is_not_repeated_and_says_it_may_have_happened(account, transport):
    transport.add(answer((503, {"error": {"code": "ServiceUnavailable"}})))
    (result,) = account.bulk_move(messages(account, "M1"), account.inbox)
    assert isinstance(result, TransportError) and result.outcome_unknown
    assert len(transport.requests) == 1


def test_a_failed_read_is_sent_again(account, transport):
    transport.add(answer((503, {"error": {"code": "ServiceUnavailable"}}))).add(answer((200, {"id": "M1"})))
    (item,) = account.fetch(messages(account, "M1"))
    assert type(item) is Message and item.id == "M1"
    assert transport.requests[0].idempotent is True  # a batch of reads may be retried by the transport


def test_a_failed_batch_stands_for_each_of_its_items_and_the_next_batch_runs(account, transport):
    lost = TransportError("connection reset")
    lost.outcome_unknown = True
    transport.add_error(lost).add(answer((204, None)))
    results = account.bulk_delete(messages(account, "M1", "M2", "M3"), chunk_size=2)
    assert results[0] is lost and results[1] is lost and results[2] is True
    assert transport.requests[0].idempotent is None  # writes: never retried behind the caller's back


def test_batches_hold_twenty_requests_at_most(account, transport):
    for size in (20, 20, 5):
        transport.add(answer(*[(204, None)] * size))
    assert (
        account.bulk_delete(messages(account, *[f"M{n}" for n in range(45)]), chunk_size=100) == [True] * 45
    )
    assert [len(subrequests(r)) for r in transport.requests] == [20, 20, 5]


# --- move, copy, send ---------------------------------------------------------------------------


def test_bulk_move_returns_the_new_ids(account, transport):
    transport.add(answer((201, {"id": "N1", "changeKey": "k1"})))
    event = CalendarItem(account=account, id="E1")
    results = account.bulk_move([*messages(account, "M1"), event], account.trash)
    assert results[0] == ("N1", "k1") and isinstance(results[1], UnsupportedFeature)
    (entry,) = subrequests(transport.requests[0])
    assert entry["url"] == f"{BASE}/messages/M1/move" and entry["body"] == {"destinationId": "deleteditems"}


def test_bulk_copy_and_a_folder_graph_cannot_take(account, transport):
    transport.add(answer((201, {"id": "N1", "changeKey": "k1"})))
    assert account.bulk_copy(messages(account, "M1"), account.inbox) == [("N1", "k1")]
    assert subrequests(transport.requests[0])[0]["url"] == f"{BASE}/messages/M1/copy"
    with pytest.raises(UnsupportedFeature, match="mail folders"):
        account.bulk_move(messages(account, "M1"), account.calendar)


def test_bulk_send(account, transport):
    transport.add(answer((202, None)))
    assert account.bulk_send(messages(account, "D1")) == [True]
    assert subrequests(transport.requests[0])[0]["url"] == f"{BASE}/messages/D1/send"
    with pytest.raises(UnsupportedFeature):
        account.bulk_send(messages(account, "D1"), save_copy=False)
    with pytest.raises(AttributeError):
        account.bulk_send(messages(account, "D1"), save_copy=False, copy_to_folder=account.sent)


# --- bulk_update --------------------------------------------------------------------------------


def test_bulk_update_patches_the_named_fields(account, transport):
    msg = Message.from_graph(
        {"id": "M1", "changeKey": "ck", "isRead": False, "subject": "s"}, account=account
    )
    msg.is_read = True
    transport.add(answer((200, {"id": "M1", "changeKey": "ck2"}), (200, {"id": "C1", "changeKey": "c2"})))
    contact = Contact.from_graph({"id": "C1", "displayName": "Ada"}, account=account)
    contact.job_title = "Programmer"
    results = account.bulk_update([(msg, ["is_read"]), (contact, ["job_title"]), (msg, [])])
    assert results[:2] == [("M1", "ck2"), ("C1", "c2")] and isinstance(results[2], ValueError)
    first, second = subrequests(transport.requests[0])
    assert (first["method"], first["url"], first["body"]) == (
        "PATCH",
        f"{BASE}/messages/M1",
        {"isRead": True},
    )
    assert (second["url"], second["body"]) == (f"{BASE}/contacts/C1", {"jobTitle": "Programmer"})
    assert msg.changekey == "ck2"
    msg.save()
    contact.save()
    assert len(transport.requests) == 1  # both count as saved


def test_an_event_is_updated_through_its_own_save(account, transport):
    event = CalendarItem.from_graph(
        {
            "id": "E1",
            "subject": "x",
            "attendees": [],
            "start": {"dateTime": "2026-12-10T09:00:00", "timeZone": "UTC"},
            "end": {"dateTime": "2026-12-10T10:00:00", "timeZone": "UTC"},
        },
        account=account,
    )
    event.subject = "y"
    transport.add({"id": "E1", "changeKey": "e2"})
    assert account.bulk_update([(event, ["subject"])]) == [("E1", "e2")]
    assert (transport.requests[0].method, transport.requests[0].path) == ("PATCH", f"{BASE}/events/E1")


# --- bulk_create --------------------------------------------------------------------------------


def test_bulk_create_drafts_events_and_contacts(account, transport):
    transport.add(answer((201, {"id": "D1", "changeKey": "k"}), (201, {"id": "D2", "changeKey": "k"})))
    drafts = account.bulk_create(account.drafts, [Message(subject="a"), Message(subject="b")])
    assert [(type(d), d.id) for d in drafts] == [(Message, "D1"), (Message, "D2")]
    assert subrequests(transport.requests[0])[0]["url"] == f"{BASE}/mailFolders/drafts/messages"
    transport.add(answer((201, {"id": "E1"})))
    (event,) = account.bulk_create(account.calendar, [CalendarItem(subject="e", start=START, end=START)])
    entry = subrequests(transport.requests[1])[0]
    assert entry["url"] == f"{BASE}/calendar/events" and entry["body"]["transactionId"]
    assert type(event) is CalendarItem and event.id == "E1"
    transport.add(answer((201, {"id": "C1"})))
    results = account.bulk_create(account.contacts, [Contact(display_name="Ada"), Contact(given_name="Bob")])
    assert results[0].id == "C1" and isinstance(results[1], ValueError)  # display_name is required
    assert len(subrequests(transport.requests[2])) == 1


def test_bulk_create_can_send(account, transport):
    transport.add(answer((202, None)))
    assert account.bulk_create(
        account.sent, [Message(subject="a", to_recipients=["x@y.com"])], message_disposition=SEND_ONLY
    ) == [True]
    entry = subrequests(transport.requests[0])[0]
    assert entry["url"] == f"{BASE}/sendMail" and entry["body"]["saveToSentItems"] is False


def test_bulk_create_refusals_stand_in_place(account, transport):
    guest = [_attendee()]
    results = account.bulk_create(
        account.calendar,
        [
            CalendarItem(subject="m", start=START, end=START, required_attendees=guest),  # would invite
            Contact(display_name="Ada"),  # not a calendar
        ],
    )
    assert all(isinstance(r, UnsupportedFeature) for r in results)
    assert transport.requests == []


def test_a_message_with_attachments_is_saved_on_its_own(account, transport):
    msg = Message(subject="a", attachments=[FileAttachment(name="a.txt", content=b"x")])
    transport.add({"id": "D1", "changeKey": "k"}, status=201)
    (result,) = account.bulk_create(account.drafts, [msg])
    assert result.id == "D1" and transport.requests[0].path == f"{BASE}/mailFolders/drafts/messages"
    assert transport.requests[0].json["attachments"][0]["name"] == "a.txt"


def _attendee():
    from ewsgraph import Attendee, Mailbox

    return Attendee(Mailbox(email_address="guest@example.com"))


# --- fetch --------------------------------------------------------------------------------------


def test_fetch_items_and_pairs(account, transport):
    transport.add(answer((200, {"id": "M1", "subject": "hello"})))
    transport.add(answer((404, not_found()), (404, not_found())))  # the pairs as messages
    transport.add(answer((200, {"id": "E1", "subject": "event"}), (404, not_found())))  # as events
    transport.add(answer((404, not_found())))  # as contacts
    results = list(account.fetch([*messages(account, "M1"), ("E1", None), ("X1", None)]))
    assert (type(results[0]), results[0].subject) == (Message, "hello")
    assert (type(results[1]), results[1].subject) == (CalendarItem, "event")
    assert isinstance(results[2], ErrorItemNotFound)
    first = subrequests(transport.requests[0])[0]["url"]
    assert first.startswith(f"{BASE}/messages/M1?$select=") and "changeKey" in first


def test_fetch_only_fields(account, transport):
    transport.add(answer((200, {"id": "M1", "subject": "hello", "changeKey": "k"})))
    (item,) = account.fetch(messages(account, "M1"), only_fields=["subject"])
    assert subrequests(transport.requests[0])[0]["url"] == f"{BASE}/messages/M1?$select=subject,changeKey"
    assert item.changekey == "k"


# --- the QuerySet methods and values_list("id", "changekey") ---------------------------------------


def test_values_list_of_id_and_changekey(account, transport):
    transport.add({"value": [{"id": "M1", "changeKey": "k1"}]})
    assert list(account.inbox.all().values_list("id", "changekey")) == [("M1", "k1")]
    assert transport.requests[0].params["$select"] == "changeKey"


def test_queryset_delete_and_move(account, transport):
    transport.add({"value": [{"id": "M1", "changeKey": "k1"}, {"id": "M2", "changeKey": "k2"}]})
    transport.add(answer((204, None), (204, None)))
    assert account.inbox.filter(is_read=True).delete() == [True, True]
    assert transport.requests[0].params["$filter"] == "isRead eq true"
    assert [e["url"] for e in subrequests(transport.requests[1])] == [
        f"{BASE}/messages/M1/permanentDelete",
        f"{BASE}/messages/M2/permanentDelete",
    ]
    transport.add({"value": [{"id": "M1", "changeKey": "k1"}]}).add(
        answer((201, {"id": "N1", "changeKey": "n"}))
    )
    assert account.inbox.all().move(account.trash) == [("N1", "n")]


def test_what_graph_has_no_api_for_explains_itself(account, transport):
    for call in (
        lambda: account.bulk_archive([], account.inbox),
        lambda: account.bulk_mark_as_junk([], True, True),
        lambda: account.export([]),
        lambda: account.upload([]),
        lambda: account.fetch_personas([]),
        lambda: account.inbox.all().archive(account.inbox),
    ):
        with pytest.raises(UnsupportedFeature):
            call()
    assert transport.requests == []
