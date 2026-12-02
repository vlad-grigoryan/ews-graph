"""exchangelib's SingleFolderQuerySet / FolderQuerySet, DistinguishedFolderId, FolderCollection.find_folders()
and resolve() on ewsgraph's folders. Offline (MockTransport)."""

import pytest

from ewsgraph import errors
from ewsgraph.folders import (
    DEEP,
    SHALLOW,
    DistinguishedFolderId,
    Folder,
    FolderCollection,
    FolderId,
    SingleFolderQuerySet,
    WellKnownFolder,
)
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

BASE = f"/users/{MAILBOX}/mailFolders"
ROOT_ID = "ROOT-id="


def row(fid, name, parent=ROOT_ID, children=0, total=0, unread=0):
    return {
        "id": fid,
        "displayName": name,
        "parentFolderId": parent,
        "childFolderCount": children,
        "totalItemCount": total,
        "unreadItemCount": unread,
    }


TREE = [
    row("inbox-id", "Inbox", children=1, total=5, unread=2),
    row("p-id", "Projects", "inbox-id", total=3),
    row("sent-id", "Sent Items", total=7),
]
ROOT = row(ROOT_ID, "Top of Information Store", parent="above-root-id", children=2)


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def tree(transport, root=True):
    if root:
        transport.add(ROOT)  # account.root.id, once per account
    transport.add({"value": TREE, "@odata.deltaLink": "https://graph.microsoft.com/v1.0/delta"})


def test_the_whole_tree_below_by_default_filtered_here(account, transport):
    query = SingleFolderQuerySet(account=account, folder=account.root)
    tree(transport)
    assert [f.name for f in query] == ["Inbox", "Projects", "Sent Items"]
    tree(transport, root=False)  # each iteration reads the tree again, as exchangelib's FindFolder does
    assert [f.name for f in query.filter(name__istartswith="in")] == ["Inbox"]
    tree(transport, root=False)
    assert [f.name for f in query.filter(total_count__gte=5, unread_count=0)] == ["Sent Items"]
    tree(transport, root=False)
    assert query.get(name="Projects").total_count == 3
    tree(transport, root=False)
    with pytest.raises(errors.MultipleObjectsReturned):
        query.get(total_count__gt=1)
    tree(transport, root=False)
    with pytest.raises(errors.DoesNotExist):
        query.get(name="Nope")
    assert transport.pending == 0


def test_shallow_gives_the_children(account, transport):
    transport.add({"value": [row("p-id", "Projects", "inbox-id")]})
    query = SingleFolderQuerySet(account=account, folder=account.inbox).depth(SHALLOW)
    assert [f.name for f in query.only("name")] == ["Projects"]
    (request,) = transport.requests
    assert request.path == f"{BASE}/inbox/childFolders"


def test_get_by_id_reads_that_folder_wherever_it_is(account, transport):
    transport.add(row("p-id", "Projects", "inbox-id"))
    folder = SingleFolderQuerySet(account=account, folder=account.root).get(id="p-id")
    assert isinstance(folder, Folder) and (folder.id, folder.name) == ("p/id", "Projects")
    assert transport.requests[0].path == f"{BASE}/p-id"
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "x"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        SingleFolderQuerySet(account=account, folder=account.root).get(id="gone")


def test_resolve_a_distinguished_folder_id(account, transport):
    transport.add(row("inbox-id", "Inbox"))
    folder = SingleFolderQuerySet(account=account, folder=DistinguishedFolderId(id="inbox")).resolve()
    assert isinstance(folder, WellKnownFolder) and folder.name == "Inbox"
    assert transport.requests[0].path == f"{BASE}/inbox"
    assert SingleFolderQuerySet(
        account=account, folder=DistinguishedFolderId(id="msgfolderroot")
    ).folder_collection.folders == (account.root,)
    other = SingleFolderQuerySet(
        account=account, folder=DistinguishedFolderId(id="inbox", mailbox="shared@example.com")
    ).folder_collection.folders[0]
    assert other.account.primary_smtp_address == "shared@example.com"
    by_id = SingleFolderQuerySet(account=account, folder=FolderId(id="p-id")).folder_collection.folders[0]
    assert isinstance(by_id, Folder) and by_id.id == "p/id"


def test_find_folders_and_resolve_of_a_collection(account, transport):
    tree(transport)
    found = list(
        FolderCollection(account=account, folders=[account.root]).find_folders(max_items=2, offset=1)
    )
    assert [f.name for f in found] == ["Projects", "Sent Items"]
    transport.add(row("p-id", "Projects renamed", "inbox-id"))
    (resolved,) = FolderCollection(account=account, folders=[Folder(account, "p-id")]).resolve()
    assert resolved.name == "Projects renamed"


def test_what_is_refused(account):
    query = SingleFolderQuerySet(account=account, folder=account.root)
    from ewsgraph import Q

    with pytest.raises(errors.UnsupportedQuery):
        query.filter(Q(name="x"))
    with pytest.raises(errors.InvalidQuery):
        query.filter(name__regex="x")
    with pytest.raises(errors.UnsupportedQuery):
        query.depth("SoftDeleted")
    assert query.depth(DEEP)._depth == DEEP


def test_root_get_folder_reads_the_folder_or_gives_none(account, transport):
    transport.add(row("p-id", "Projects", "inbox-id"))
    folder = account.root.get_folder(Folder(id="p-id"))
    assert (folder.id, folder.name, folder.account) == ("p/id", "Projects", account)
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "x"}}, status=404)
    assert account.root.get_folder(Folder(id="gone")) is None
    with pytest.raises(ValueError):
        account.root.get_folder(Folder(account))
