"""walk(), glob(), tree(), absolute and creating / renaming / moving / deleting mail folders (v0.2)."""

from __future__ import annotations

import pytest

from ewsgraph import errors
from ewsgraph.folders import FOLDER_SELECT, Folder, FolderCollection
from ewsgraph.folders._hierarchy import DELTA_PAGE_SIZE
from ewsgraph.items import HARD_DELETE, MOVE_TO_DELETED_ITEMS, SOFT_DELETE
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

BASE = f"/users/{MAILBOX}/mailFolders"
ROOT_ID = "ROOT-id="


def row(fid, name, parent=ROOT_ID, children=0, total=0):
    return {"id": fid, "displayName": name, "parentFolderId": parent, "childFolderCount": children,
            "totalItemCount": total, "unreadItemCount": 0}


# Inbox/{Projects/{2026, archive}, Receipts}, Sent Items, Deleted Items; delta order is Graph's
TREE = [
    row("inbox-id", "Inbox", children=2),
    row("sent-id", "Sent Items"),
    row("p-id", "Projects", "inbox-id", children=2),
    row("trash-id", "Deleted Items"),
    row("r-id", "Receipts", "inbox-id"),
    row("2026-id", "2026", "p-id"),
    row("a-id", "archive", "p-id"),
]
ROOT = row(ROOT_ID, "Top of Information Store", parent="above-root-id", children=3)


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def add_delta(transport, rows=TREE, pages=1):
    """mailFolders/delta: `pages` pages with nextLink, then a last page with the deltaLink."""
    size = -(-len(rows) // pages)
    chunks = [rows[i:i + size] for i in range(0, len(rows), size)] or [[]]
    for n, chunk in enumerate(chunks):
        if n < len(chunks) - 1:
            transport.add({"value": chunk, "@odata.nextLink": f"https://graph.microsoft.com/v1.0/next{n}"})
        else:
            transport.add({"value": chunk, "@odata.deltaLink": "https://graph.microsoft.com/v1.0/delta"})


def names(folders):
    return [f.name for f in folders]


# --- walk ----------------------------------------------------------------------------------------


def test_root_walk_is_one_listing_depth_first(account, transport):
    transport.add(ROOT)  # account.root.id, once per account
    add_delta(transport, pages=2)
    found = account.root.walk()
    assert isinstance(found, FolderCollection)
    assert names(found) == ["Inbox", "Projects", "2026", "archive", "Receipts", "Sent Items", "Deleted Items"]
    get_root, delta, page2 = transport.requests
    assert (get_root.method, get_root.path) == ("GET", f"{BASE}/msgfolderroot")
    assert (delta.method, delta.path) == ("GET", f"{BASE}/delta")
    assert dict(delta.params) == {"$select": FOLDER_SELECT}
    assert delta.headers == {"Prefer": f"odata.maxpagesize={DELTA_PAGE_SIZE}"}
    assert page2.path.endswith("/next0")
    assert all(r.mailbox == MAILBOX for r in transport.requests)


def test_walk_links_parents_and_counts_without_more_requests(account, transport):
    transport.add(ROOT)
    add_delta(transport)
    found = {f.name: f for f in account.root.walk()}
    sent = len(transport.requests)
    assert found["Inbox"].parent is account.root
    assert found["2026"].parent is found["Projects"] and found["Projects"].parent is found["Inbox"]
    assert found["Projects"].child_folder_count == 2 and found["Inbox"].id == "inbox/id"
    assert found["archive"].absolute == "/root/Top of Information Store/Inbox/Projects/archive"
    top = account.msg_folder_root
    assert top.parts == [top]
    parts = found["archive"].parts
    assert parts == [top, found["Inbox"], found["Projects"], found["archive"]]
    assert [f.name for f in parts[len(top.parts):]] == ["Inbox", "Projects", "archive"]
    parts.clear()
    assert found["archive"].parts[-1] is found["archive"]
    assert len(transport.requests) == sent


def test_a_folder_in_the_listing_needs_no_get_for_its_name(account, transport):
    add_delta(transport)
    folder = Folder(account, "p-id")
    assert names(folder.walk()) == ["2026", "archive"]
    assert folder.name == "Projects" and len(transport.requests) == 1


def test_walk_of_a_subfolder(account, transport):
    transport.add(row("inbox-id", "Inbox", children=2))  # account.inbox.id
    add_delta(transport)
    found = account.inbox.walk()
    assert names(found) == ["Projects", "2026", "archive", "Receipts"]
    assert found.folders[0].parent is account.inbox
    assert transport.requests[0].path == f"{BASE}/inbox"


def test_walk_of_a_leaf_is_empty(account, transport):
    add_delta(transport)
    assert list(Folder(account, "r-id").walk()) == []


def test_walk_skips_removed_entries(account, transport):
    transport.add(ROOT)
    add_delta(transport, [*TREE[:2], {"id": "gone-id", "@removed": {"reason": "deleted"}}])
    assert names(account.root.walk()) == ["Inbox", "Sent Items"]


def test_walk_of_a_folder_that_does_not_exist(account, transport):
    add_delta(transport)
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "not found"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        Folder(account, "missing-id").walk()


def test_unsaved_folder_cannot_be_walked(account, transport):
    for method, args in (("walk", ()), ("glob", ("*",)), ("tree", ())):
        with pytest.raises(ValueError, match="never saved"):
            getattr(Folder(parent=account.inbox, name="New"), method)(*args)
    assert transport.requests == []


# --- glob ----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "start,pattern,expected",
    [
        ("root", "*", ["Inbox", "Sent Items", "Deleted Items"]),
        ("root", "inbox", ["Inbox"]),  # case-insensitive, as exchangelib
        ("root", "Inbox/*", ["Projects", "Receipts"]),
        ("root", "Inbox/Proj*/2*", ["2026"]),
        ("root", "**/ARCH*", ["archive"]),
        ("root", "**", ["Inbox", "Projects", "2026", "archive", "Receipts", "Sent Items", "Deleted Items"]),
        ("root", "Top of Information Store/Inbox", ["Inbox"]),  # exchangelib's root lies above
        ("root", "Top of Information Store", ["Top of Information Store"]),
        ("root", "/Sent*", ["Sent Items"]),
        ("root", "Nothing/*", []),
        ("projects", "../Receipts", ["Receipts"]),
        ("projects", "..", ["Projects", "Receipts"]),  # ".." alone: "*" in the parent
        ("projects", "/Deleted Items", ["Deleted Items"]),
    ],
)
def test_glob_patterns(account, transport, start, pattern, expected):
    transport.add(ROOT)
    add_delta(transport)
    folder = account.root
    if start == "projects":
        add_delta(transport)
        folder = account.root.glob("Inbox/Projects").folders[0]
    assert names(folder.glob(pattern)) == expected


def test_glob_dot_dot_at_the_root(account, transport):
    transport.add(ROOT)
    add_delta(transport)
    with pytest.raises(ValueError, match="Already at top"):
        account.root.glob("../x")


def test_glob_needs_a_string(account, transport):
    with pytest.raises(TypeError):
        account.root.glob(None)
    assert transport.requests == []


# --- tree ----------------------------------------------------------------------------------------


def test_tree_draws_like_exchangelib(account, transport):
    transport.add(ROOT)
    add_delta(transport)
    assert account.root.tree() == (
        "Top of Information Store\n"
        "├── Deleted Items\n"
        "├── Inbox\n"
        "│   ├── Projects\n"
        "│   │   ├── 2026\n"
        "│   │   └── archive\n"
        "│   └── Receipts\n"
        "└── Sent Items"
    )


def test_tree_matches_exchangelib_on_the_test_tenant(account, transport):
    """exchangelib's output for the same folders on the test tenant (12.11.2026)."""
    tag = "ewsgraph-walk-65299a"
    add_delta(transport, [row("t-id", tag, children=2), row("A-id", "A", "t-id", 1),
                          row("a2-id", "a2", "t-id"), row("B-id", "B", "A-id", 1), row("C-id", "C", "B-id")])
    assert Folder(account, "t-id").tree() == (
        f"{tag}\n├── A\n│   └── B\n│       └── C\n└── a2"
    )


# --- absolute ------------------------------------------------------------------------------------


def test_absolute_of_well_known_folders(account, transport):
    transport.add(row("inbox-id", "Inbox"))  # account.inbox metadata
    transport.add(ROOT)  # account.root metadata (its id and name)
    assert account.inbox.absolute == "/root/Top of Information Store/Inbox"
    assert account.inbox.parts == [account.root, account.inbox]
    assert account.root.absolute == "/root/Top of Information Store"
    assert len(transport.requests) == 2


# --- save: create --------------------------------------------------------------------------------


def test_create_a_folder(account, transport):
    transport.add(row("new-id", "Projects", "inbox-id"), status=201)
    new = Folder(parent=account.inbox, name="Projects")
    assert new.save() is new
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", f"{BASE}/inbox/childFolders")
    assert request.json == {"displayName": "Projects"} and request.mailbox == MAILBOX
    assert new.id == "new/id" and new.folder_id == "new-id" and new.parent is account.inbox
    assert new.total_count == 0 and len(transport.requests) == 1
    assert repr(new) == "Folder(id='new/id', name='Projects')"


def test_create_under_a_created_folder(account, transport):
    transport.add(row("p-id", "Projects", "inbox-id"), status=201)
    transport.add(row("q-id", "2026", "p-id"), status=201)
    parent = Folder(parent=account.inbox, name="Projects").save()
    child = Folder(parent=parent, name="2026").save()
    assert transport.requests[1].path == f"{BASE}/p-id/childFolders" and child.parent is parent


def test_create_with_a_taken_name(account, transport):
    transport.add({"error": {"code": "ErrorFolderExists",
                             "message": "A folder with the specified name already exists."}}, status=409)
    new = Folder(parent=account.inbox, name="Projects")
    with pytest.raises(errors.ErrorFolderExists, match="'Projects' already exists") as info:
        new.save()
    assert isinstance(info.value, errors.GraphHTTPError) and info.value.status == 409
    assert new.id is None


def test_create_under_a_missing_parent(account, transport):
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "not found"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        Folder(parent=Folder(account, "gone-id"), name="X").save()


def test_create_needs_a_parent_a_name_and_no_update_fields(account, transport):
    with pytest.raises(ValueError, match="parent"):
        Folder(root=account.root, name="X").save()
    with pytest.raises(ValueError, match="name"):
        Folder(parent=account.inbox).save()
    with pytest.raises(ValueError, match="update_fields"):
        Folder(parent=account.inbox, name="X").save(update_fields=["name"])
    with pytest.raises(ValueError, match="never saved"):
        Folder(parent=Folder(parent=account.inbox, name="Unsaved"), name="X").save()
    assert transport.requests == []


def test_a_mail_folder_cannot_be_created_under_a_calendar(account, transport):
    with pytest.raises(errors.UnsupportedFeature, match="Calendar"):
        Folder(parent=account.calendar, name="X").save()
    assert transport.requests == []


# --- save: rename --------------------------------------------------------------------------------


def test_rename(account, transport):
    transport.add({"value": [row("p-id", "Projects", "inbox-id")]})
    folder = account.inbox / "Projects"
    folder.name = "Projects 2026"
    transport.add(row("p-id", "Projects 2026", "inbox-id"))
    assert folder.save() is folder
    request = transport.requests[1]
    assert (request.method, request.path) == ("PATCH", f"{BASE}/p-id")
    assert request.json == {"displayName": "Projects 2026"}
    assert folder.name == "Projects 2026"
    folder.save()  # nothing changed since: no request
    assert len(transport.requests) == 2


def test_save_without_a_change_sends_nothing(account, transport):
    account.inbox.save()  # Graph refuses even a same-name PATCH of a well-known folder (400)
    assert transport.requests == []


def test_rename_with_update_fields_and_by_constructor(account, transport):
    transport.add(row("p-id", "New", "inbox-id"))
    Folder(account, "p-id", name="New").save()
    transport.add(row("p-id", "New", "inbox-id"))
    Folder(account, "p-id", name="New").save(update_fields=["name"])
    assert [r.json for r in transport.requests] == [{"displayName": "New"}] * 2


def test_only_the_name_can_be_saved(account, transport):
    with pytest.raises(errors.UnsupportedFeature, match="folder_class"):
        Folder(account, "p-id").save(update_fields=["name", "folder_class"])
    assert transport.requests == []


def test_rename_to_a_taken_name(account, transport):
    transport.add({"error": {"code": "ErrorFolderExists", "message": "exists"}}, status=409)
    folder = Folder(account, "p-id", parent=account.inbox, name="Receipts")
    with pytest.raises(errors.ErrorFolderExists):
        folder.save()


# --- move ----------------------------------------------------------------------------------------


def test_move(account, transport):
    transport.add(row("p-id", "Projects", ROOT_ID))
    folder = Folder(account, "p-id", parent=account.inbox)
    assert folder.move(account.root) is None  # as exchangelib
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", f"{BASE}/p-id/move")
    assert request.json == {"destinationId": "msgfolderroot"}
    assert folder.parent is account.root and folder.id == "p/id"
    assert folder.parent_folder_id == ROOT_ID.replace("-", "/")  # ids in EWS's form


def test_move_checks_its_arguments(account, transport):
    with pytest.raises(TypeError):
        Folder(account, "p-id").move("inbox")
    with pytest.raises(ValueError, match="never saved"):
        Folder(account, "p-id").move(Folder(parent=account.inbox, name="Unsaved"))
    assert transport.requests == []


# --- delete --------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "delete_type,method,suffix,body",
    [
        (None, "POST", "/permanentDelete", None),  # exchangelib's default: HARD_DELETE
        (HARD_DELETE, "POST", "/permanentDelete", None),
        (SOFT_DELETE, "DELETE", "", None),
        (MOVE_TO_DELETED_ITEMS, "POST", "/move", {"destinationId": "deleteditems"}),
    ],
)
def test_delete(account, transport, delete_type, method, suffix, body):
    transport.add(None, status=204)
    folder = Folder(account, "p-id")
    folder.delete() if delete_type is None else folder.delete(delete_type=delete_type)
    request = transport.requests[0]
    assert (request.method, request.path, request.json) == (method, f"{BASE}/p-id{suffix}", body)
    assert folder.id is None  # as exchangelib
    with pytest.raises(ValueError, match="never saved"):
        folder.delete()


def test_delete_checks_the_type(account, transport):
    with pytest.raises(ValueError, match="delete_type"):
        Folder(account, "p-id").delete(delete_type="Shred")
    assert transport.requests == []


def test_delete_a_missing_folder(account, transport):
    transport.add({"error": {"code": "ErrorItemNotFound", "message": "not found"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        Folder(account, "gone-id").delete()
