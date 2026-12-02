"""in_reply_to, references, conversation_topic (MAPI properties), unique_body (uniqueBody), webLink and
the events' is_response_requested / is_online_meeting. Offline (MockTransport); every value checked
against EWS on the test tenant, 15.11.2026."""

import pytest

from ewsgraph import EWSDateTime
from ewsgraph.errors import UnsupportedFeature
from ewsgraph.fields import UTC, HTMLBody
from ewsgraph.items import CalendarItem, Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_threading_properties_are_read_on_access(account, transport):
    msg = Message(account=account, folder=account.inbox, id="M1", changekey="ck")
    transport.add({"id": "M1", "singleValueExtendedProperties": [{"id": "String 0x1042", "value": "<a@x>"}]})
    assert msg.in_reply_to == "<a@x>"
    request = transport.requests[0]
    assert (request.path, request.params) == (
        f"/users/{MAILBOX}/messages/M1",
        {"$select": "id", "$expand": "singleValueExtendedProperties($filter=id eq 'String 0x1042')"},
    )
    transport.add({"id": "M1"})
    assert msg.references is None
    transport.add({"id": "M1", "singleValueExtendedProperties": [{"id": "String 0x70", "value": "Topic"}]})
    assert msg.conversation_topic == "Topic"


def test_threading_cannot_be_set(account):
    msg = Message(account=account, folder=account.drafts, subject="x")
    for name in ("in_reply_to", "references"):
        with pytest.raises(UnsupportedFeature, match="reply"):
            setattr(msg, name, "<a@x>")


def test_unique_body_reads_on_access_or_with_only(account, transport):
    transport.add(
        {
            "value": [
                {
                    "id": "M1",
                    "changeKey": "ck",
                    "uniqueBody": {"contentType": "html", "content": "<p>new</p>"},
                }
            ]
        }
    )
    (msg,) = account.inbox.all().only("subject", "unique_body")
    assert transport.requests[0].params["$select"] == "subject,uniqueBody,changeKey"
    assert msg.unique_body == "<p>new</p>" and type(msg.unique_body) is HTMLBody
    msg = Message(account=account, folder=account.inbox, id="M2", changekey="ck")
    transport.add({"uniqueBody": {"contentType": "html", "content": ""}})
    assert msg.unique_body is None
    with pytest.raises(Exception, match="no Microsoft Graph equivalent"):  # Graph events have no uniqueBody
        CalendarItem.get_field("unique_body")


def test_the_event_flags_and_the_web_link(account, transport):
    transport.add(
        {
            "value": [
                {
                    "id": "E1",
                    "subject": "x",
                    "responseRequested": False,
                    "isOnlineMeeting": True,
                }
            ]
        }
    )
    (event,) = account.calendar.all()
    assert (event.is_response_requested, event.is_online_meeting) == (False, True)
    transport.add({"value": [{"id": "M1", "webLink": "https://outlook.office365.com/owa/?ItemID=M1&exvsurl=1"}]})
    (msg,) = account.inbox.all()
    assert msg.web_client_read_form_query_string == "https://outlook.office365.com/owa/?ItemID=M1&exvsurl=1"
    start = EWSDateTime(2026, 12, 1, 10, tzinfo=UTC)
    transport.add({"id": "E2", "changeKey": "ck"})
    CalendarItem(
        account=account,
        folder=account.calendar,
        subject="y",
        start=start,
        end=start,
        is_response_requested=False,
    ).save()
    body = transport.requests[2].json
    assert (
        body["responseRequested"] is False and "isOnlineMeeting" not in body
    )  # read-only, as in exchangelib


def test_exchangelib_internal_names_import():
    from ewsgraph.fields import ExtendedPropertyField
    from ewsgraph.properties import FieldPath

    assert (
        FieldPath("subject").field == "subject" and ExtendedPropertyField.__name__ == "ExtendedPropertyField"
    )
