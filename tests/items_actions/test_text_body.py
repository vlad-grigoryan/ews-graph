"""only() with fields the item reads itself (attachments, mime_content, text_body), and item.text_body
(exchangelib's plain-text body, Graph's Prefer: outlook.body-content-type="text"). Offline."""

import pytest

from ewsgraph.errors import MissingPermission, UnsupportedField
from ewsgraph.items import CalendarItem, Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

PREFER = 'outlook.body-content-type="text"'


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def rows(*ids):
    return {"value": [{"id": i, "changeKey": f"ck-{i}", "subject": f"s {i}"} for i in ids]}


def text_answer(*texts):
    return {
        "responses": [
            {
                "id": str(n),
                "status": 200,
                "headers": {},
                "body": {"body": {"contentType": "text", "content": t}},
            }
            for n, t in enumerate(texts)
        ][::-1]
    }


def test_only_takes_fields_the_item_reads_itself(account, transport):
    transport.add({"value": []}).add({"value": []})
    list(account.inbox.all().only("subject", "attachments", "text_body"))
    list(account.inbox.all().only("mime_content"))
    assert transport.requests[0].params["$select"] == "subject,hasAttachments,changeKey"
    assert transport.requests[1].params["$select"] == "changeKey"
    for query in (
        lambda: account.inbox.filter(text_body="x"),
        lambda: account.inbox.all().order_by("attachments"),
    ):
        with pytest.raises(UnsupportedField):
            list(query())


def test_one_item_reads_its_text_once(account, transport):
    msg = Message(account=account, folder=account.inbox, id="M/1", changekey="ck")
    transport.add({"body": {"contentType": "text", "content": "Hello\r\n"}})
    assert msg.text_body == "Hello\r\n" and msg.text_body == "Hello\r\n"
    (request,) = transport.requests
    assert (request.method, request.path) == ("GET", f"/users/{MAILBOX}/messages/M-1")
    assert request.params == {"$select": "body"} and request.headers["Prefer"] == PREFER
    msg.changekey = "ck2"  # changed on the server: read again
    transport.add({"body": {"contentType": "text", "content": ""}})
    assert msg.text_body is None  # an empty body, as in exchangelib
    assert Message(account=account).text_body is None and len(transport.requests) == 2  # unsaved: nothing


def test_a_query_fetches_the_texts_of_twenty_items_in_one_batch(account, transport):
    ids = [f"M{n}" for n in range(25)]
    transport.add(rows(*ids))
    transport.add(text_answer(*[f"text {i}" for i in ids[:20]]))
    transport.add(text_answer(*[f"text {i}" for i in ids[20:]]))
    texts = [m.text_body for m in account.inbox.all()]
    assert texts == [f"text {i}" for i in ids]
    listing, first, second = transport.requests
    assert listing.params["$select"].count("body") == 1  # the list itself stays as it was
    assert (first.path, len(first.json["requests"]), len(second.json["requests"])) == ("/$batch", 20, 5)
    entry = first.json["requests"][0]
    assert entry == {
        "id": "0",
        "method": "GET",
        "url": f"/users/{MAILBOX}/messages/M0?$select=body",
        "headers": {"Prefer": PREFER},
    }


def test_a_query_that_never_reads_the_text_sends_nothing_more(account, transport):
    transport.add(rows("A", "B"))
    assert [m.subject for m in account.inbox.all()] == ["s A", "s B"]
    assert len(transport.requests) == 1


def test_values_list_reads_it_too(account, transport):
    transport.add(rows("A", "B")).add(text_answer("a", "b"))
    assert list(account.inbox.all().values_list("text_body", flat=True)) == ["a", "b"]


def test_events_read_it_from_events(account, transport):
    event = CalendarItem(account=account, folder=account.calendar, id="E1", changekey="ck")
    transport.add({"body": {"contentType": "text", "content": "Agenda"}})
    assert event.text_body == "Agenda"
    assert transport.requests[0].path == f"/users/{MAILBOX}/events/E1"


def test_a_missing_permission_is_named(account, transport):
    msg = Message(account=account, folder=account.inbox, id="M1", changekey="ck")
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        msg.text_body  # noqa: B018
    assert info.value.required == ("Mail.Read",)
