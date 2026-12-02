"""Message.refresh() and the meeting messages' refresh(): exchangelib's Item.refresh() on Graph. Offline."""

import pytest

from ewsgraph.errors import ErrorItemNotFound, MissingPermission
from ewsgraph.items import MeetingRequest, Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

PATH = f"/users/{MAILBOX}/messages/MSG-1"


@pytest.fixture
def transport():
    return MockTransport()


def graph_message(**extra):
    return {"id": "MSG/1", "changeKey": "ck1", "subject": "Report", "isRead": False, "isDraft": True,
            "body": {"contentType": "text", "content": "v1"}, **extra}


def read(transport, **extra):
    account = make_account(transport)
    return Message.from_graph(graph_message(**extra), account=account, folder=account.drafts)


def test_refresh_reloads_every_field_and_returns_self(transport):
    msg = read(transport)
    folder = msg.folder
    transport.add(graph_message(changeKey="ck2", subject="Report v2", isRead=True,
                                body={"contentType": "html", "content": "<p>v2</p>"}))
    assert msg.refresh() is msg
    request = transport.requests[0]
    assert (request.method, request.path) == ("GET", PATH)
    assert request.params["$select"] == ",".join(Message.default_select())
    assert (msg.subject, msg.is_read, msg.changekey) == ("Report v2", True, "ck2")
    assert msg.body == "<p>v2</p>" and type(msg.body).__name__ == "HTMLBody"
    assert msg.folder is folder  # exchangelib's refresh() keeps the folder too


def test_local_changes_are_replaced_and_save_compares_with_the_server(transport):
    msg = read(transport)
    msg.subject = "local edit"
    transport.add(graph_message(subject="Report v2"))
    msg.refresh()
    assert msg.subject == "Report v2"  # as in exchangelib: the server's value wins
    msg.save()
    assert len(transport.requests) == 1  # nothing changed since the refresh: no PATCH
    msg.importance = "High"
    transport.add({"id": "MSG/1", "changeKey": "ck3"})
    msg.save()
    assert transport.requests[-1].method == "PATCH" and transport.requests[-1].json == {"importance": "high"}


def test_a_field_cleared_on_the_server_reads_none(transport):
    msg = read(transport, categories=["Red"])
    transport.add(graph_message(categories=[]))
    assert msg.refresh().categories is None  # exchangelib: no categories is None


def test_attachments_are_listed_again_and_known_objects_kept(transport):
    msg = read(transport, hasAttachments=True)
    entry = {"@odata.type": "#microsoft.graph.fileAttachment", "id": "F1", "name": "a.pdf",
             "contentType": "application/pdf", "size": 10, "isInline": False}
    transport.add({"value": [entry]})
    (known,) = msg.attachments
    transport.add(graph_message(hasAttachments=True))
    msg.refresh()
    transport.add({"value": [entry, {**entry, "id": "F2", "name": "b.pdf"}]})
    first, second = msg.attachments
    assert first is known and second.name == "b.pdf"
    assert [r.path for r in transport.requests][-1] == f"{PATH}/attachments"


def test_a_meeting_request_refreshes_as_itself(transport):
    account = make_account(transport)
    request_json = graph_message(**{"@odata.type": "#microsoft.graph.eventMessageRequest",
                                    "meetingMessageType": "meetingRequest"})
    item = Message.from_graph(request_json, account=account)
    assert type(item) is MeetingRequest
    transport.add({**request_json, "subject": "Moved meeting"})
    assert item.refresh() is item and item.subject == "Moved meeting"
    assert transport.requests[0].path == PATH


def test_refresh_needs_an_account_and_an_id(transport):
    with pytest.raises(ValueError, match="must have an ID"):
        Message(account=make_account(transport), subject="new").refresh()
    with pytest.raises(ValueError, match="must have an account"):
        Message(id="MSG/1").refresh()
    assert transport.requests == []


def test_a_deleted_message_raises_item_not_found(transport):
    msg = read(transport)
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "The specified object was not found."}},
                  status=404)
    with pytest.raises(ErrorItemNotFound):
        msg.refresh()
    assert msg.subject == "Report"  # unchanged


def test_refresh_needs_mail_read(transport):
    msg = read(transport)
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        msg.refresh()
    assert info.value.required == ("Mail.Read",)


def test_queried_items_carry_their_changekey(transport):
    # Graph sends changeKey only when it is selected (tenant 14.11.2026); exchangelib items always have one
    account = make_account(transport)
    transport.add({"value": [graph_message()]}).add({"value": [graph_message()]})
    (full,) = account.inbox.all()[:1]
    (only,) = account.inbox.all().only("subject")[:1]
    assert full.changekey == only.changekey == "ck1"
    for request in transport.requests:
        assert "changeKey" in request.params["$select"].split(",")
