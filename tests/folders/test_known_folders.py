"""exchangelib's folder classes (Inbox, Messages, DeletedItems...) for isinstance() on ewsgraph's
folders, as exchangelib 5.6 answers it. Offline (MockTransport)."""

import pytest

from ewsgraph.errors import UnsupportedFeature
from ewsgraph.folders import (
    AllItems,
    Calendar,
    Conflicts,
    DeletedItems,
    Folder,
    Inbox,
    Messages,
    MsgFolderRoot,
    Root,
    RSSFeeds,
    SentItems,
    SyncIssues,
)
from ewsgraph.folders.known import _GRAPH_MAIL_NAMES
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def ids_answer(missing=("conflicts",)):
    """$batch answer for the well-known names: ids "<name>-id", 404 for `missing`."""
    responses = []
    for n, name in enumerate(_GRAPH_MAIL_NAMES):
        if name in missing:
            responses.append(
                {
                    "id": str(n),
                    "status": 404,
                    "headers": {},
                    "body": {"error": {"code": "ErrorItemNotFound", "message": "x"}},
                }
            )
        else:
            responses.append({"id": str(n), "status": 200, "headers": {}, "body": {"id": f"{name}-id"}})
    return {"responses": responses[::-1]}


def test_well_known_folders_need_no_request(account, transport):
    assert isinstance(account.inbox, Inbox) and not isinstance(
        account.inbox, Messages
    )  # as in exchangelib 5.6
    assert isinstance(account.sent, SentItems) and isinstance(account.sent, Messages)
    assert isinstance(account.trash, DeletedItems) and not isinstance(account.trash, (Messages, Inbox))
    assert isinstance(account.root, Root) and isinstance(account.root, MsgFolderRoot)
    assert not isinstance(account.root, Messages)
    assert transport.requests == []


def test_found_folders_are_told_apart_by_id_with_one_batch(account, transport):
    transport.add(ids_answer())
    inbox, other, sync = (Folder(account, fid) for fid in ("inbox-id", "projects-id", "syncissues-id"))
    assert isinstance(inbox, Inbox) and not isinstance(inbox, Messages)
    assert isinstance(other, Messages) and not isinstance(other, (Inbox, SyncIssues, Conflicts))
    assert isinstance(sync, SyncIssues) and not isinstance(sync, Messages)
    (request,) = transport.requests  # every check after the first answers from the ids it got
    assert (request.method, request.path) == ("POST", "/$batch")
    urls = [r["url"] for r in request.json["requests"]]
    assert urls[0] == f"/users/{MAILBOX}/mailFolders/{_GRAPH_MAIL_NAMES[0]}?$select=id"
    assert len(urls) == len(_GRAPH_MAIL_NAMES)


def test_classes_graph_has_no_mail_folder_for_match_nothing(account, transport):
    transport.add(ids_answer())
    folder = Folder(account, "projects-id")
    assert not isinstance(folder, (AllItems, RSSFeeds))  # RSSFeeds: Graph gives no container class
    assert not isinstance(account.calendar, Messages) and not isinstance("inbox", Inbox)
    assert isinstance(account.calendar, Calendar)


def test_these_classes_are_not_created(account):
    with pytest.raises(UnsupportedFeature, match="WellKnownFolder"):
        Inbox(account=account)
