"""CalendarItem.resources (Graph attendees of type resource) and the id objects exchangelib returns
(ConversationId, ParentFolderId). Offline (MockTransport)."""

import pytest

from ewsgraph import EWSDateTime
from ewsgraph.errors import UnsupportedFeature
from ewsgraph.fields import UTC, Attendee, Mailbox
from ewsgraph.items import CalendarItem, Contact, Message
from ewsgraph.properties import ConversationId, ParentFolderId
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import make_account

START = EWSDateTime(2026, 12, 1, 10, tzinfo=UTC)
ATTENDEES = [
    {
        "type": "required",
        "emailAddress": {"name": "Bob", "address": "bob@example.com"},
        "status": {"response": "none"},
    },
    {
        "type": "resource",
        "emailAddress": {"name": "Room 7", "address": "room7@example.com"},
        "status": {"response": "accepted"},
    },
]


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_resources_are_the_resource_attendees(account, transport):
    transport.add({"value": [{"id": "E1", "subject": "x", "attendees": ATTENDEES}]})
    (event,) = account.calendar.all()
    assert [a.mailbox.email_address for a in event.resources] == ["room7@example.com"]
    assert [a.mailbox.email_address for a in event.required_attendees] == ["bob@example.com"]
    assert event.optional_attendees is None


def test_a_resource_is_written_in_the_one_attendees_list(account, transport):
    event = CalendarItem(
        account=account,
        folder=account.calendar,
        subject="x",
        start=START,
        end=START.replace(hour=11),
        required_attendees=["bob@example.com"],
        resources=[Attendee(mailbox=Mailbox(email_address="room7@example.com"))],
    )
    with pytest.raises(UnsupportedFeature):  # Graph mails a resource its invitation too
        event.save()
    transport.add({"id": "E1", "changeKey": "ck"})
    event.save(send_meeting_invitations="SendToAllAndSaveCopy")
    assert transport.requests[0].json["attendees"] == [
        {"emailAddress": {"address": "bob@example.com"}, "type": "required"},
        {"emailAddress": {"address": "room7@example.com"}, "type": "resource"},
    ]


def test_conversation_and_parent_folder_ids(account, transport):
    transport.add({"value": [{"id": "M1", "conversationId": "C1", "parentFolderId": "F1"}]})
    (msg,) = account.inbox.all()
    assert msg.conversation_id == ConversationId(id="C1") and msg.conversation_id.id == "C1"
    assert isinstance(msg.parent_folder_id, ParentFolderId) and msg.parent_folder_id.id == "F1"
    assert repr(msg.conversation_id) == "ConversationId(id='C1', changekey=None)"
    transport.add({"value": []}).add({"value": []})
    list(account.inbox.filter(conversation_id=ConversationId(id="C1")))
    list(account.inbox.filter(parent_folder_id="F1"))
    assert transport.requests[1].params["$filter"] == "conversationId eq 'C1'"
    assert transport.requests[2].params["$filter"] == "parentFolderId eq 'F1'"
    assert "parentFolderId" in Contact.default_select() and "parentFolderId" in Message.default_select()


def test_conversation_ids_in_ews_form_as_exchangelib_returns_them(account, transport):
    graph = "AAQkAGIy-eyjd_U="  # Graph: "-" for EWS's "/", "_" for "+"
    transport.add({"value": [{"id": "M1", "conversationId": graph}]})
    (msg,) = account.inbox.all()
    assert msg.conversation_id == "AAQkAGIy/eyjd+U="
    transport.add({"value": []}).add({"value": []})
    list(account.inbox.filter(conversation_id=msg.conversation_id))
    list(account.inbox.filter(conversation_id=graph))  # Graph's form works too
    assert [r.params["$filter"] for r in transport.requests[1:]] == [f"conversationId eq '{graph}'"] * 2
