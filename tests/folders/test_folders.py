"""Stream D1: folders on Graph mailFolders (offline: ewsgraph.testing.MockTransport)."""

from __future__ import annotations

import httpx
import pytest

from ewsgraph import errors
from ewsgraph.folders import (
    CHILDREN_PAGE_SIZE,
    FOLDER_SELECT,
    Folder,
    FolderCollection,
    WellKnownFolder,
    odata_string,
)
from ewsgraph.items import Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

BASE = f"/users/{MAILBOX}/mailFolders"
ROOT_ID = "ROOT-id="
INBOX_ID = "INBOX-id="


def folder_json(fid, name, *, parent=ROOT_ID, total=0, unread=0, children=0):
    return {
        "id": fid,
        "displayName": name,
        "parentFolderId": parent,
        "childFolderCount": children,
        "totalItemCount": total,
        "unreadItemCount": unread,
    }


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def assert_all_for_mailbox(transport):
    assert transport.requests, "expected requests"
    assert all(r.mailbox == MAILBOX for r in transport.requests)


# --- well-known folders --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "attr,name",
    [("inbox", "inbox"), ("sent", "sentitems"), ("drafts", "drafts"), ("trash", "deleteditems"),
     ("junk", "junkemail"), ("outbox", "outbox"), ("msg_folder_root", "msgfolderroot"),
     ("root", "msgfolderroot")],
)
def test_well_known_folders_are_addressed_by_name_without_requests(account, transport, attr, name):
    folder = getattr(account, attr)
    assert isinstance(folder, WellKnownFolder)
    assert folder.folder_id == name
    assert folder.collection_path == f"{BASE}/{name}/messages"
    assert folder.mailbox == MAILBOX and folder.transport is transport
    assert folder.item_model is Message and dict(folder.base_params) == {}
    assert repr(folder) == f"WellKnownFolder({name!r})" and str(folder) == f"WellKnownFolder ({name})"
    assert transport.requests == []


def test_root_is_msg_folder_root(account):
    assert account.root is account.msg_folder_root
    assert account.inbox.root is account.root


def test_well_known_name_must_be_a_non_empty_string(account):
    for bad in ("", None, 3):
        with pytest.raises(ValueError):
            WellKnownFolder(account, bad)


def test_metadata_is_fetched_once_with_exchangelib_names(account, transport):
    transport.add(folder_json(INBOX_ID, "Inbox", total=12, unread=3, children=2))
    inbox = account.inbox
    assert inbox.name == "Inbox"
    assert (inbox.id, inbox.total_count, inbox.unread_count, inbox.child_folder_count) == (
        INBOX_ID.replace("-", "/"), 12, 3, 2)  # ids in EWS's form (ewsgraph._ids)
    assert inbox.parent_folder_id == ROOT_ID.replace("-", "/")
    assert inbox.changekey is None  # Graph mailFolders have no changeKey
    assert len(transport.requests) == 1
    req = transport.requests[0]
    assert (req.method, req.path, dict(req.params)) == ("GET", f"{BASE}/inbox", {"$select": FOLDER_SELECT})
    assert set(FOLDER_SELECT.split(",")) == {
        "id", "displayName", "parentFolderId", "childFolderCount", "totalItemCount", "unreadItemCount"}
    assert str(inbox) == "WellKnownFolder (Inbox)"
    assert_all_for_mailbox(transport)


def test_refresh_fetches_again_and_returns_self(account, transport):
    transport.add(folder_json(INBOX_ID, "Inbox", total=1)).add(folder_json(INBOX_ID, "Inbox", total=5))
    inbox = account.inbox
    assert inbox.total_count == 1
    assert inbox.refresh() is inbox
    assert inbox.total_count == 5
    assert len(transport.requests) == 2


def test_missing_folder_raises_error_folder_not_found(account, transport):
    body = {"error": {"code": "ErrorItemNotFound", "message": "The specified object was not found"}}
    transport.add(body, status=404)
    folder = Folder(account, "gone")
    with pytest.raises(errors.ErrorFolderNotFound) as info:
        folder.refresh()
    exc = info.value
    assert isinstance(exc, errors.ErrorItemNotFound)  # except ErrorItemNotFound still works
    assert exc.status == 404 and exc.code == "ErrorItemNotFound"
    assert "gone" in str(exc) and MAILBOX in str(exc)


def test_404_about_the_mailbox_is_not_turned_into_folder_not_found(account, transport):
    transport.add({"error": {"code": "ErrorInvalidUser", "message": "The requested user is invalid"}},
                  status=404)
    with pytest.raises(errors.ErrorItemNotFound) as info:
        account.inbox.refresh()
    assert not isinstance(info.value, errors.ErrorFolderNotFound)
    assert info.value.code == "ErrorInvalidUser"


def test_other_errors_pass_through(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied"}}, status=403)
    with pytest.raises(errors.ErrorAccessDenied):
        _ = account.inbox.name


# --- folder / "Name" -----------------------------------------------------------------------------


def test_truediv_filters_child_folders_by_display_name(account, transport):
    transport.add({"value": [folder_json("A-id", "Projects", parent=INBOX_ID, total=4)]})
    projects = account.inbox / "Projects"
    assert isinstance(projects, Folder)
    assert projects.folder_id == "A-id" and projects.id == "A/id"  # Graph's form in paths, EWS's outside
    assert (projects.name, projects.total_count) == ("Projects", 4)
    req = transport.requests[0]
    assert (req.method, req.path) == ("GET", f"{BASE}/inbox/childFolders")
    assert dict(req.params) == {
        "$filter": "displayName eq 'Projects'", "$select": FOLDER_SELECT, "$top": "1"}
    assert projects.parent is account.inbox  # known from the navigation, no request
    assert len(transport.requests) == 1
    assert projects.collection_path == f"{BASE}/A-id/messages"
    assert repr(projects) == "Folder(id='A/id', name='Projects')"


def test_truediv_escapes_quotes_in_the_name(account, transport):
    transport.add({"value": [folder_json("Q-id", "O'Brien's")]})
    account.inbox / "O'Brien's"
    assert transport.requests[0].params["$filter"] == "displayName eq 'O''Brien''s'"
    assert odata_string("it's") == "'it''s'"


def test_chain_uses_the_id_of_each_step(account, transport):
    transport.add({"value": [folder_json("A/1=", "A", parent=ROOT_ID)]})
    transport.add({"value": [folder_json("B-id", "B", parent="A/1=")]})
    b = account.root / "A" / "B"
    assert b.id == "B/id"  # Graph's "B-id" in EWS's form (ewsgraph._ids)
    assert [r.path for r in transport.requests] == [
        f"{BASE}/msgfolderroot/childFolders",
        f"{BASE}/A-1%3D/childFolders",  # ids go to Graph in its form ('/' -> '-') ...
    ]
    assert b.parent.folder_id == "A-1="  # ... and folder_id is Graph's form (destinationId)
    assert b.parent.parent is account.root
    assert_all_for_mailbox(transport)


def test_truediv_without_match_raises_error_folder_not_found(account, transport):
    transport.add({"value": []})
    with pytest.raises(errors.ErrorFolderNotFound, match="No subfolder with name 'Nope'"):
        account.inbox / "Nope"


def test_truediv_on_missing_parent_folder_raises_error_folder_not_found(account, transport):
    transport.add({"error": {"code": "ErrorItemNotFound"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        Folder(account, "deleted-id") / "X"


def test_truediv_takes_the_first_of_several_matches_like_exchangelib(account, transport):
    transport.add({"value": [folder_json("1", "Dup")]})
    assert (account.inbox / "Dup").id == "1"
    assert transport.requests[0].params["$top"] == "1"


def test_floordiv_raises_on_several_matches(account, transport):
    transport.add({"value": [folder_json("1", "Dup"), folder_json("2", "dup")]})
    with pytest.raises(errors.MultipleObjectsReturned):
        account.inbox // "Dup"
    assert transport.requests[0].params["$top"] == "2"


def test_floordiv_single_match_and_no_match(account, transport):
    transport.add({"value": [folder_json("1", "One")]}).add({"value": []})
    assert (account.inbox // "One").id == "1"
    with pytest.raises(errors.ErrorFolderNotFound):
        account.inbox // "None"


def test_name_with_slash_is_one_name_not_a_path(account, transport):
    transport.add({"value": [folder_json("1", "a/b")]})
    account.inbox / "a/b"
    assert transport.requests[0].params["$filter"] == "displayName eq 'a/b'"


def test_non_string_name_is_rejected_before_any_request(account, transport):
    with pytest.raises(TypeError):
        account.inbox / 3
    assert transport.requests == []


def test_dot_and_dotdot(account, transport):
    inbox = account.inbox
    assert inbox / "." is inbox and inbox // "." is inbox
    transport.add({"value": [folder_json("A-id", "A", parent=INBOX_ID)]})
    child = inbox / "A"
    assert child / ".." is inbox and child // ".." is inbox
    with pytest.raises(ValueError, match="Already at top"):
        account.root / ".."
    assert account.root.parent is None
    assert len(transport.requests) == 1


def test_exchangelib_top_of_information_store_path(account, transport):
    """exchangelib's root is above msgfolderroot; ewsgraph's root is msgfolderroot itself."""
    transport.add({"value": [folder_json(INBOX_ID, "Inbox")]})
    inbox = account.root / "Top of Information Store" / "Inbox"
    assert inbox.id == INBOX_ID.replace("-", "/")  # EWS's form
    assert [r.path for r in transport.requests] == [f"{BASE}/msgfolderroot/childFolders"]
    assert account.root / "top of information store" is account.root
    assert account.root // "Top of Information Store" is account.root
    assert account.msg_folder_root / "Informationslagerets øverste niveau" is account.root
    assert len(transport.requests) == 1


def test_localized_top_of_information_store_name(account, transport):
    transport.add({"value": []})  # no child folder of that name ...
    transport.add(folder_json(ROOT_ID, "Haut de la banque d'informations", parent="hidden"))
    assert account.root / "Haut de la banque d'informations" is account.root  # ... it is root itself
    assert [r.path for r in transport.requests] == [
        f"{BASE}/msgfolderroot/childFolders", f"{BASE}/msgfolderroot"]
    transport.add({"value": []})
    with pytest.raises(errors.ErrorFolderNotFound):
        account.root / "Elsewhere"
    assert len(transport.requests) == 3  # root metadata is cached: one more request only


def test_top_of_information_store_is_an_ordinary_name_below_root(account, transport):
    transport.add({"value": []})
    with pytest.raises(errors.ErrorFolderNotFound):
        account.inbox / "Top of Information Store"
    assert transport.requests[0].params["$filter"] == "displayName eq 'Top of Information Store'"


def test_parent_of_a_top_level_well_known_folder_is_root(account, transport):
    transport.add(folder_json(INBOX_ID, "Inbox", parent=ROOT_ID))  # inbox metadata
    transport.add(folder_json(ROOT_ID, "Top of Information Store", parent="hidden"))  # root metadata
    assert account.inbox / ".." is account.root
    assert [r.path for r in transport.requests] == [f"{BASE}/inbox", f"{BASE}/msgfolderroot"]
    assert account.inbox.parent is account.root  # cached
    assert len(transport.requests) == 2


def test_parent_of_a_folder_by_id(account, transport):
    transport.add(folder_json("C-id", "C", parent="P-id"))  # C
    transport.add(folder_json(ROOT_ID, "Top", parent="hidden"))  # root
    parent = Folder(account, "C-id").parent
    assert isinstance(parent, Folder) and parent.id == "P/id"
    assert len(transport.requests) == 2  # the parent's own metadata is lazy


def test_root_addressed_by_id_has_no_parent(account, transport):
    transport.add(folder_json(ROOT_ID, "Top", parent="hidden"))  # the folder itself
    transport.add(folder_json(ROOT_ID, "Top", parent="hidden"))  # account.root
    assert Folder(account, ROOT_ID).parent is None


def test_refresh_drops_the_parent_when_the_folder_moved(account, transport):
    transport.add({"value": [folder_json("A-id", "A", parent=INBOX_ID)]})
    child = account.inbox / "A"
    transport.add(folder_json("A-id", "A", parent="OTHER-id"))
    transport.add(folder_json(ROOT_ID, "Top", parent="hidden"))
    child.refresh()
    assert child.parent.id == "OTHER/id"


# --- children ------------------------------------------------------------------------------------


def test_children_follow_every_page(account, transport):
    next_link = f"https://graph.microsoft.com/v1.0{BASE}/inbox/childFolders?%24skiptoken=X"
    transport.add({"value": [folder_json("1", "One", parent=INBOX_ID)], "@odata.nextLink": next_link})
    transport.add({"value": [folder_json("2", "Two", parent=INBOX_ID)]})
    children = account.inbox.children
    assert isinstance(children, FolderCollection) and len(children) == 2
    assert [f.name for f in children] == ["One", "Two"]
    assert all(f.parent is account.inbox for f in children)
    first, second = transport.requests
    assert (first.path, dict(first.params)) == (
        f"{BASE}/inbox/childFolders", {"$select": FOLDER_SELECT, "$top": str(CHILDREN_PAGE_SIZE)})
    assert second.path == next_link and dict(second.params) == {}
    assert_all_for_mailbox(transport)


def test_children_of_a_leaf_is_empty(account, transport):
    transport.add({"value": []})
    children = Folder(account, "leaf").children
    assert len(children) == 0 and list(children) == [] and not children


def test_children_of_missing_folder_raises_error_folder_not_found(account, transport):
    transport.add({"error": {"code": "ErrorItemNotFound"}}, status=404)
    with pytest.raises(errors.ErrorFolderNotFound):
        _ = Folder(account, "gone").children


# --- item queries --------------------------------------------------------------------------------


def test_query_methods_delegate_to_queryset(account, transport):
    transport.add({"value": [{"id": "m1", "subject": "Hi", "isRead": False}]})
    folder = Folder(account, "F/1")
    items = list(folder.filter(is_read=False))
    assert [m.id for m in items] == ["m1"]
    assert items[0].folder is folder
    req = transport.requests[0]
    assert req.path == f"{BASE}/F-1/messages"
    assert req.params["$filter"] == "isRead eq false"
    assert_all_for_mailbox(transport)


def test_well_known_query_path_is_unchanged(account, transport):
    transport.add({"value": []})
    assert list(account.inbox.all()) == []
    assert transport.requests[0].path == f"{BASE}/inbox/messages"


def test_order_by_only_get_exclude(account, transport):
    transport.add({"value": [{"id": "m1", "subject": "S"}]})
    assert account.inbox.get(subject="S").id == "m1"
    assert transport.requests[0].params["$filter"] == "subject eq 'S'"
    assert account.inbox.only("subject").ir.select == ("subject",)
    assert account.inbox.order_by("-datetime_received").ir.order_by[0].descending
    transport.add({"value": []})
    assert list(account.inbox.exclude(subject="S")) == []
    assert transport.requests[1].params["$filter"] == "not(subject eq 'S')"


def test_none_sends_nothing(account, transport):
    qs = account.inbox.none()
    assert list(qs) == [] and qs.count() == 0 and qs.exists() is False
    assert list(qs.filter(subject="x")) == []
    with pytest.raises(errors.DoesNotExist):
        qs.get(subject="x")
    assert transport.requests == []


def test_test_access(account, transport):
    transport.add({"value": []})
    assert account.inbox.test_access() is True
    transport.add({"error": {"code": "ErrorAccessDenied"}}, status=403)
    with pytest.raises(errors.ErrorAccessDenied):
        account.inbox.test_access()


# --- Folder construction -------------------------------------------------------------------------


def test_folder_exchangelib_keywords(account, transport):
    f = Folder(root=account.root, id="X-id", changekey="ignored")
    assert f.account is account and f.folder_id == "X-id" and f.changekey is None
    g = Folder(account, id="Y-id")
    assert g.folder_id == "Y-id"
    assert Folder(account, "Z", id="Z").folder_id == "Z"
    with pytest.raises(ValueError):
        Folder(account, "A", id="B")
    assert Folder(account, "A", folder_class="IPF.Note").folder_id == "A"  # a mail folder
    with pytest.raises(errors.UnsupportedFeature, match="IPF.Appointment"):
        Folder(parent=account.inbox, name="Cal", folder_class="IPF.Appointment")
    with pytest.raises(TypeError, match="colour"):
        Folder(account, "A", colour="red")
    unbound = Folder(id="A")  # exchangelib's reference to look up: root.get_folder(Folder(id=...))
    assert unbound.account is None and unbound.id == "A"
    with pytest.raises(ValueError, match="account"):
        Folder(name="New")
    for bad in ("", 5):
        with pytest.raises(ValueError):
            Folder(account, bad)
    assert transport.requests == []


def test_unsaved_folder_has_no_id_and_cannot_be_queried(account, transport):
    new = Folder(parent=account.inbox, name="New")
    assert new.account is account and new.name == "New" and new.id is None
    assert new.parent is account.inbox and new.total_count is None
    assert str(new) == "Folder (New)" and repr(new) == "Folder(name='New')"
    for action in (lambda: new.folder_id, lambda: new.all(), lambda: new.children,
                   lambda: new / "x", new.refresh):
        with pytest.raises(ValueError, match="never saved"):
            action()
    assert transport.requests == []


def test_name_can_be_set_locally_and_survives_a_refresh(account, transport):
    transport.add({"value": [folder_json("A-id", "A")]})
    folder = account.inbox / "A"
    folder.name = "Renamed"
    assert folder.name == "Renamed"
    transport.add(folder_json("A-id", "A", total=3))
    folder.refresh()
    assert folder.name == "Renamed" and folder.total_count == 3  # unsaved, as in exchangelib
    assert len(transport.requests) == 2


# --- not in v0.1 ---------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "method", ["empty", "wipe", "people", "subscribe_to_pull", "subscribe_to_streaming"],
)
def test_other_exchangelib_methods_raise_unsupported_feature(account, transport, method):
    with pytest.raises(errors.UnsupportedFeature):
        getattr(account.inbox, method)()
    assert transport.requests == []


@pytest.mark.parametrize("field", ["folder_class", "permission_set", "effective_rights"])
def test_unmapped_fields_raise_unsupported_field(account, transport, field):
    with pytest.raises(errors.UnsupportedField) as info:
        getattr(account.inbox, field)
    assert info.value.model == "Folder" and info.value.field == field
    assert transport.requests == []


# --- FolderCollection ----------------------------------------------------------------------------


def test_folder_collection_queries_one_folder_only(account, transport):
    single = FolderCollection(account, iter([account.inbox]))
    transport.add({"value": []})
    assert list(single.filter(is_read=True)) == []
    assert single.folders == (account.inbox,)
    assert list(single.none()) == []
    several = FolderCollection(account, [account.inbox, account.junk])
    for call in (several.all, several.none, several.people, lambda: several.filter(subject="x"),
                 lambda: several.exclude(subject="x"), lambda: several.get(subject="x")):
        with pytest.raises(errors.UnsupportedFeature, match="2 folders"):
            call()
    with pytest.raises(errors.UnsupportedFeature, match="0 folders"):
        FolderCollection(account, []).all()
    assert len(transport.requests) == 1


# --- over HTTP: the transport encodes the OData literal ------------------------------------------


class _StaticToken:
    client_id = "client-d1"
    tenant_id = "tenant-d1"

    def get_token(self, force_refresh=False, rejected_token=None):
        return "token"


def test_display_name_filter_survives_url_encoding():
    from ewsgraph import Account, Configuration
    from ewsgraph.transport import FailFast, HttpTransport

    name = "R&D #1 'x' 100% é+"
    seen = []

    def handler(request: httpx.Request) -> httpx.Response:
        seen.append(request)
        return httpx.Response(200, json={"value": [folder_json("id-1", name)]})

    client = httpx.Client(transport=httpx.MockTransport(handler))
    transport = HttpTransport(_StaticToken(), retry_policy=FailFast(), http_client=client)
    account = Account(MAILBOX, config=Configuration(credentials=_StaticToken(), transport=transport))
    folder = account.inbox / name
    assert folder.name == name
    (request,) = seen
    assert request.url.path == f"/v1.0{BASE}/inbox/childFolders"
    assert request.url.params["$filter"] == "displayName eq 'R&D #1 ''x'' 100% é+'"
    assert request.url.params["$top"] == "1"
