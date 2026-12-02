"""sync_items() and sync_hierarchy() on Graph's delta queries (ewsgraph._sync), offline."""

from __future__ import annotations

import pytest

from ewsgraph import _sync, errors
from ewsgraph.folders import Folder, FolderCollection
from ewsgraph.items import Contact, Message
from ewsgraph.properties import FolderId, ItemId
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

DELTA = f"/users/{MAILBOX}/mailFolders/inbox/messages/delta"
NEXT = "https://graph.microsoft.com/v1.0/next-page"
LINK1 = "https://graph.microsoft.com/v1.0/delta?$deltatoken=one"
LINK2 = "https://graph.microsoft.com/v1.0/delta?$deltatoken=two"


def message(mid, subject="s", is_read=False):
    return {
        "@odata.type": "#microsoft.graph.message",
        "id": mid,
        "changeKey": "CK",
        "subject": subject,
        "isRead": is_read,
        "parentFolderId": "INBOX",
    }


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def first_sync(account, transport, ids=("M-1", "M-2")):
    transport.add({"value": [message(ids[0])], "@odata.nextLink": NEXT})
    transport.add({"value": [message(i) for i in ids[1:]], "@odata.deltaLink": LINK1})
    changes = list(account.inbox.sync_items())
    return changes


def test_first_sync_reports_every_item_as_create(account, transport):
    changes = first_sync(account, transport)
    assert [kind for kind, _ in changes] == ["create", "create"]
    assert all(isinstance(item, Message) for _, item in changes)
    assert [item.id for _, item in changes] == ["M/1", "M/2"]  # EWS's form, as everywhere
    first, second = transport.requests
    assert first.path == DELTA and first.headers["Prefer"] == "odata.maxpagesize=100"
    assert "isRead" in first.params["$select"].split(",") and "changeKey" in first.params["$select"]
    assert second.path == NEXT and second.params == {}
    assert account.inbox.item_sync_state.startswith(_sync.STATE_PREFIX)


def test_next_sync_tells_create_update_delete_and_read_flag(account, transport):
    first_sync(account, transport, ids=("M-1", "M-2", "M-3"))
    state = account.inbox.item_sync_state
    transport.add(
        {
            "value": [
                {"@odata.type": "#microsoft.graph.message", "id": "M-1", "@removed": {"reason": "deleted"}},
                {
                    "@odata.type": "#microsoft.graph.message",
                    "id": "M-2",
                    "parentFolderId": "INBOX",
                    "isRead": True,
                },
                message("M-3", "changed"),
                message("M-4", "new"),
            ],
            "@odata.deltaLink": LINK2,
        }
    )
    changes = list(account.inbox.sync_items())
    assert transport.requests[-1].path == LINK1  # the state's deltaLink, verbatim
    assert changes[0] == ("delete", ItemId("M/1"))
    assert changes[1] == ("read_flag_change", (ItemId("M/2"), True))
    assert changes[2][0] == "update" and changes[2][1].subject == "changed"
    assert changes[3][0] == "create" and changes[3][1].subject == "new"
    assert account.inbox.item_sync_state != state
    # a third round knows M-4 and has forgotten M-1
    transport.add({"value": [message("M-4"), message("M-1")], "@odata.deltaLink": LINK1})
    assert [kind for kind, _ in account.inbox.sync_items()] == ["update", "create"]


def test_a_given_sync_state_wins_over_the_folders(account, transport):
    first_sync(account, transport)
    older = account.inbox.item_sync_state
    transport.add({"value": [], "@odata.deltaLink": LINK2})
    list(account.inbox.sync_items())
    transport.add({"value": [message("M-1")], "@odata.deltaLink": LINK2})
    assert [kind for kind, _ in account.inbox.sync_items(sync_state=older)] == ["update"]
    assert transport.requests[-1].path == LINK1


def test_the_state_is_set_only_when_the_generator_is_used_up(account, transport):
    transport.add({"value": [message("M-1")], "@odata.nextLink": NEXT})
    changes = account.inbox.sync_items()
    next(changes)
    assert account.inbox.item_sync_state is None


def test_a_short_row_for_an_unknown_item_reads_the_item(account, transport):
    first_sync(account, transport)
    transport.add({"value": [{"id": "M-9", "isRead": True}], "@odata.deltaLink": LINK2})
    transport.add(message("M-9", "fetched", is_read=True))
    ((change, item),) = account.inbox.sync_items()
    assert change == "create" and item.subject == "fetched"
    assert transport.requests[-1].path == f"/users/{MAILBOX}/mailFolders/inbox/messages/M-9"


def test_ignore_skips_items_in_either_id_form(account, transport):
    transport.add({"value": [message("M-1"), message("M-2")], "@odata.deltaLink": LINK1})
    changes = list(account.inbox.sync_items(ignore=[ItemId("M/1")]))
    assert [item.id for _, item in changes] == ["M/2"]
    transport.add({"value": [message("M-1")], "@odata.deltaLink": LINK2})
    assert list(account.inbox.sync_items(ignore=["M-1"])) == []
    transport.add({"value": [message("M-1")], "@odata.deltaLink": LINK2})
    assert [kind for kind, _ in account.inbox.sync_items()] == ["update"]  # ignored, but known


def test_only_fields_and_page_size(account, transport):
    transport.add({"value": [], "@odata.deltaLink": LINK1})
    list(account.inbox.sync_items(only_fields=["subject"], max_changes_returned=10))
    request = transport.requests[0]
    assert request.params["$select"] == "changeKey,subject,isRead"
    assert request.headers["Prefer"] == "odata.maxpagesize=10"


@pytest.mark.parametrize(
    "kwargs, error",
    [
        ({"sync_scope": "NormalAndAssociatedItems"}, errors.UnsupportedFeature),
        ({"sync_scope": "Other"}, errors.InvalidEnumValue),
        ({"max_changes_returned": 0}, ValueError),
        ({"max_changes_returned": "5"}, errors.InvalidTypeError),
        ({"sync_state": "H4sIAAAAAAAEAO29B2AcSZYlJi9tynt"}, ValueError),  # exchangelib's (EWS's) state
    ],
)
def test_refusals_come_before_any_request(account, transport, kwargs, error):
    with pytest.raises(error):
        list(account.inbox.sync_items(**kwargs))
    assert transport.requests == []


def test_an_exchangelib_state_says_to_start_again(account):
    with pytest.raises(ValueError, match="sync_state=None"):
        list(account.inbox.sync_items(sync_state="H4sIAAAAAAAEAO29B2AcSZYlJi9tynt"))


def test_calendar_sync_items_is_refused(account, transport):
    with pytest.raises(errors.UnsupportedFeature) as info:
        account.calendar.sync_items()
    assert "calendar.view" in info.value.replacement
    assert transport.requests == []


def test_contacts_sync_items(account, transport):
    transport.add(
        {"value": [{"id": "C-1", "displayName": "Ada", "changeKey": "K"}], "@odata.deltaLink": LINK1}
    )
    ((change, item),) = account.contacts.sync_items()
    assert change == "create" and isinstance(item, Contact) and item.id == "C/1"
    assert transport.requests[0].path.endswith("/contacts/delta")
    assert "isRead" not in transport.requests[0].params["$select"]
    assert account.contacts.item_sync_state.startswith(_sync.STATE_PREFIX)


def test_folder_collection_syncs_its_one_folder(account, transport):
    transport.add({"value": [message("M-1")], "@odata.deltaLink": LINK1})
    changes = list(FolderCollection(account, [account.inbox]).sync_items())
    assert [kind for kind, _ in changes] == ["create"]
    with pytest.raises(errors.UnsupportedFeature, match="over 2 folders"):
        list(FolderCollection(account, [account.inbox, account.sent]).sync_items())


def test_state_round_trip():
    known = {_sync._hash("A-b"): 0, _sync._hash("C-d"): _sync._hash("A-b")}
    state = _sync.encode_state(LINK1, known)
    assert _sync.decode_state(state, "x") == (LINK1, known)
    assert _sync._hash("A-b") == _sync._hash("A/b")  # Graph's and EWS's form of one id
    with pytest.raises(ValueError, match="damaged"):
        _sync.decode_state(_sync.STATE_PREFIX + "!!!", "x")


# --- sync_hierarchy -------------------------------------------------------------------------------------


def folder(fid, name, parent):
    return {
        "id": fid,
        "displayName": name,
        "parentFolderId": parent,
        "childFolderCount": 0,
        "totalItemCount": 0,
        "unreadItemCount": 0,
    }


def test_hierarchy_of_the_root(account, transport):
    transport.add(
        {"value": [folder("F-1", "Inbox", "ROOT"), folder("F-2", "Sub", "F-1")], "@odata.deltaLink": LINK1}
    )
    changes = list(account.root.sync_hierarchy())
    assert [(kind, f.name) for kind, f in changes] == [("create", "Inbox"), ("create", "Sub")]
    assert all(isinstance(f, Folder) for _, f in changes)
    assert transport.requests[0].path == f"/users/{MAILBOX}/mailFolders/delta"
    removed = {"id": "F-2", "@removed": {"reason": "deleted"}}
    transport.add(
        {
            "value": [removed, folder("F-1", "Inbox 2", "ROOT"), folder("F-3", "New", "F-1")],
            "@odata.deltaLink": LINK2,
        }
    )
    changes = list(account.root.sync_hierarchy())
    assert changes[0] == ("delete", FolderId("F/2"))
    assert [(kind, f.name) for kind, f in changes[1:]] == [("update", "Inbox 2"), ("create", "New")]


def test_hierarchy_below_a_folder_follows_moves(account, transport):
    parent = Folder(account, "P-1")
    transport.add(
        {
            "value": [
                folder("P-1", "Parent", "ROOT"),
                folder("C-1", "Child", "P-1"),
                folder("G-1", "Grandchild", "C-1"),
                folder("O-1", "Other", "ROOT"),
            ],
            "@odata.deltaLink": LINK1,
        }
    )
    changes = list(parent.sync_hierarchy())
    assert [f.name for _, f in changes] == ["Child", "Grandchild"]
    transport.add(
        {"value": [folder("C-1", "Child", "ROOT"), folder("O-1", "Other", "P-1")], "@odata.deltaLink": LINK2}
    )
    changes = list(parent.sync_hierarchy())
    assert changes[0] == ("delete", FolderId("C/1"))  # moved out from under the folder
    assert changes[1][0] == "create" and changes[1][1].name == "Other"  # moved in


def test_contacts_hierarchy_is_refused(account, transport):
    with pytest.raises(errors.UnsupportedFeature):
        list(account.contacts.sync_hierarchy())
    assert transport.requests == []
