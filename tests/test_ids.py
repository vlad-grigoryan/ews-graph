"""Ids in exchangelib's (EWS's) form outside, Graph's form in requests (ewsgraph._ids). Offline; the
mapping was checked against EWS on the test tenant for messages, events, occurrences, contacts,
folders and attachments (15.11.2026)."""

from ewsgraph._ids import event_changekey_to_ews, path_id, to_ews, to_graph
from ewsgraph.folders import Folder
from ewsgraph.items import CalendarItem, Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

GRAPH = "AAMkAGIy-ZTc4_Y2Q="
EWS = "AAMkAGIy/ZTc4+Y2Q="


def test_the_two_forms():
    assert to_ews(GRAPH) == EWS and to_graph(EWS) == GRAPH
    assert to_ews(EWS) == EWS and to_graph(GRAPH) == GRAPH  # safe to repeat
    assert to_ews(None) is None and path_id(EWS) == "AAMkAGIy-ZTc4_Y2Q%3D"


def test_an_events_changekey_gets_ews_head_back():
    assert (
        event_changekey_to_ews("oE+Ay++ycEuIMeUH9WJNfQAAAF4w+g==")
        == "DwAAABYAAACgT4DL77JwS4gx5Qf1Yk19AAAAXjD6"
    )
    assert (
        event_changekey_to_ews("DwAAABYAAACgT4DL77JwS4gx5Qf1Yk19AAAAXjD6")
        == "DwAAABYAAACgT4DL77JwS4gx5Qf1Yk19AAAAXjD6"
    )
    assert event_changekey_to_ews("not base64!") == "not base64!"


def test_items_read_and_requested():
    transport = MockTransport()
    account = make_account(transport)
    transport.add({"value": [{"id": GRAPH, "changeKey": "CQAA_x-y", "parentFolderId": "F-1"}]})
    (msg,) = account.inbox.all()
    assert (msg.id, msg.changekey, msg.parent_folder_id) == (EWS, "CQAA+x/y", "F/1")
    transport.add({"id": GRAPH})
    msg.refresh()
    assert transport.requests[1].path == f"/users/{MAILBOX}/messages/{GRAPH.replace('=', '%3D')}"
    event = CalendarItem(account=account, id=GRAPH, changekey="oE+Ay++ycEuIMeUH9WJNfQAAAF4w+g==")
    assert (event.id, event.changekey) == (EWS, "DwAAABYAAACgT4DL77JwS4gx5Qf1Yk19AAAAXjD6")


def test_an_id_stored_from_exchangelib_works():
    transport = MockTransport()
    account = make_account(transport)
    transport.add({"id": GRAPH, "subject": "x"})
    stored = Message(account=account, folder=account.inbox, id=EWS)
    stored.refresh()
    assert transport.requests[0].path.endswith(f"/messages/{GRAPH.replace('=', '%3D')}")
    transport.add({"id": "F-1", "displayName": "Projects"})
    folder = Folder(account, "F/1")  # EWS's form of Graph's "F-1"
    folder.refresh()
    assert transport.requests[1].path == f"/users/{MAILBOX}/mailFolders/F-1" and folder.id == "F/1"
    transport.add({"responses": [{"id": "0", "status": 200, "headers": {}, "body": {"id": GRAPH}}]})
    (fetched,) = account.fetch([(EWS, None)])
    assert fetched.id == EWS
