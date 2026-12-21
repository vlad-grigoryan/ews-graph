"""Folders (stream D1): exchangelib's folder API on Microsoft Graph mailFolders.

v0.1 (PLAN.md, "Что покрывает v1"):

- ``account.inbox``, ``.sent``, ``.drafts``, ``.trash``, ``.junk``, ``.outbox``, ``.msg_folder_root``,
  ``.root``: ``WellKnownFolder(account, well_known_name)``, addressed by Graph's well-known name
  (``/mailFolders/inbox``). account.py builds them.
- ``Folder(account, folder_id)``: a folder addressed by its id, in EWS's form (as exchangelib and
  ``folder.id`` give it) or Graph's (ewsgraph._ids). exchangelib's ``Folder(root=account.root, id=...)``
  works too.
- ``folder / "Name"`` and ``folder // "Name"``: ``GET .../mailFolders/{id}/childFolders`` with
  ``$filter=displayName eq 'Name'``; no match raises ``ErrorFolderNotFound``.
- ``folder.children``: every child folder, all pages (``@odata.nextLink``).
- Metadata with exchangelib's names, fetched lazily on first access and again by ``refresh()``:
  ``id``, ``name`` (displayName), ``total_count`` (totalItemCount), ``unread_count``
  (unreadItemCount), ``child_folder_count`` (childFolderCount), ``parent_folder_id``, ``parent``.
- Item queries as in exchangelib: ``all()``, ``filter()``, ``exclude()``, ``get()``, ``none()``
  (plus ``order_by()`` and ``only()``), delegated to ``ewsgraph.query.QuerySet``.

v0.2:

- ``walk()``, ``glob(pattern)``, ``tree()``: one listing of the whole mail folder tree
  (``GET mailFolders/delta``, see _hierarchy.py), then exchangelib's algorithms on it. Mail folders
  only: calendars, contacts, tasks and notes are not Graph mailFolders.
- ``absolute``: exchangelib's path string, ``/root/Top of Information Store/Inbox/...``.
- ``Folder(parent=..., name=...).save()`` creates (``POST childFolders``; ``ErrorFolderExists`` for a
  taken name), ``folder.name = ...; folder.save()`` renames (``PATCH displayName``),
  ``folder.move(to_folder)`` moves, ``folder.delete()`` deletes: HARD_DELETE (exchangelib's default)
  ``POST permanentDelete``, SOFT_DELETE ``DELETE`` (to Recoverable Items), MOVE_TO_DELETED_ITEMS a
  move to Deleted Items.

Every folder object satisfies ``ewsgraph.contracts.QuerySource`` and carries ``folder_id``: a string
valid in ``{mailbox_path}/mailFolders/{folder_id}`` and as Graph ``destinationId``.

The other exchangelib folder operations at the end of ``BaseFolder`` (empty, wipe, sync, subscriptions
...) raise ``UnsupportedFeature`` before any request.
"""

from __future__ import annotations

from collections.abc import Iterable, Iterator, Mapping
from contextlib import contextmanager
from typing import Any

from .._ids import path_id, to_ews, to_graph
from ..constants import HARD_DELETE, MOVE_TO_DELETED_ITEMS, SOFT_DELETE
from ..contracts import GraphRequest
from ..errors import (
    ErrorFolderExists,
    ErrorFolderNotFound,
    ErrorItemNotFound,
    GraphHTTPError,
    MultipleObjectsReturned,
    UnsupportedFeature,
    UnsupportedField,
)

__all__ = [
    "CHILDREN_PAGE_SIZE",
    "FOLDER_SELECT",
    "BaseFolder",
    "Folder",
    "FolderCollection",
    "RootOfHierarchy",
    "WellKnownFolder",
    "odata_string",
]

# Graph mailFolder properties behind exchangelib's folder fields. mailFolder has no changeKey and
# no folder class in v1.0.
FOLDER_SELECT = ",".join(
    ("id", "displayName", "parentFolderId", "childFolderCount", "totalItemCount", "unreadItemCount")
)
CHILDREN_PAGE_SIZE = 100  # Graph's default page is 10 (PLAN.md, "Лимиты Graph")
MSG_FOLDER_ROOT = "msgfolderroot"
# exchangelib's MsgFolderRoot.LOCALIZED_NAMES. exchangelib's root lies one level above msgfolderroot,
# so its scripts write `account.root / "Top of Information Store" / "Inbox"`; ewsgraph's root *is*
# msgfolderroot, and that step returns it.
_MSG_FOLDER_ROOT_NAMES = frozenset(
    name.casefold()
    for name in ("Top of Information Store", "Informationslagerets øverste niveau", "信息存储顶部")
)

# 404 codes that mean "this folder does not exist". Others ("ErrorInvalidUser",
# "MailboxNotEnabledForRESTAPI") are about the mailbox and keep their own error.
_MISSING_FOLDER_CODES = frozenset({None, "ErrorItemNotFound", "ErrorFolderNotFound"})

_UNKNOWN: Any = object()  # parent not looked up yet

_MAIL_FOLDER_CLASS = "IPF.Note"
_NO_SUBSCRIPTIONS = "Graph has no pull or streaming subscriptions, only webhooks (/subscriptions)."


def odata_string(value: str) -> str:
    """OData string literal: single quotes doubled. URL-encoding is the transport's job."""
    return "'" + value.replace("'", "''") + "'"


def _not_in_v01(method: str, version: str | None, reason: str, replacement: str | None = None):
    """A method that raises UnsupportedFeature before any request (never AttributeError)."""

    def unsupported(self: Any, *args: Any, **kwargs: Any) -> Any:
        when = f"arrives in ewsgraph {version}" if version else "is not supported by ewsgraph v0.1"
        raise UnsupportedFeature(
            f"{type(self).__name__}.{method}() {when}.", reason=reason, replacement=replacement
        )

    unsupported.__name__ = unsupported.__qualname__ = method
    unsupported.__doc__ = f"Not in ewsgraph v0.1: raises UnsupportedFeature. {reason}"
    return unsupported


def _unsupported_field(name: str, reason: str, graph_property: str | None = None):
    def getter(self: Any) -> Any:
        raise UnsupportedField("Folder", name, reason=reason, graph_property=graph_property)

    getter.__name__ = name
    getter.__doc__ = f"Raises UnsupportedField: {reason}"
    return property(getter)


class BaseFolder:
    """What WellKnownFolder and Folder share: QuerySource, metadata, navigation, item queries."""

    def __init__(self, account: Any, *, parent: Any = _UNKNOWN):
        self.account = account
        self.base_params: dict[str, str] = {}
        self._data: dict[str, Any] = {}  # Graph mailFolder properties known so far
        self._loaded = False  # True once _data holds a full Graph response
        self._parent = parent
        self._renamed = False  # name set locally, not saved yet
        self.item_sync_state: str | None = None  # set by sync_items() (ewsgraph._sync)
        self.folder_sync_state: str | None = None  # set by sync_hierarchy()

    # --- identity -------------------------------------------------------------------------------

    @property
    def folder_id(self) -> str:
        """Value usable in Graph paths and as destinationId: well-known name or folder id."""
        raise NotImplementedError

    @property
    def _addressable(self) -> bool:
        """False for a Folder that was never saved (it has no id to send to Graph)."""
        return True

    def _require_id(self, operation: str) -> None:
        if not self._addressable:
            raise ValueError(
                f"{operation}: this Folder has no id because it was never saved (or was deleted). "
                "Create it with save(), or address an existing folder with Folder(account, folder_id) "
                "or folder / 'Name'."
            )

    def _is_msg_folder_root(self) -> bool:
        return False

    def _label(self) -> str:
        name = self._data.get("displayName")
        return f"{name!r}" if name else repr(self.folder_id)

    def __str__(self) -> str:
        # exchangelib's format, without a request: the name if known, else the folder id
        name = self._data.get("displayName")
        if name is None and self._addressable:
            name = self.folder_id
        return f"{type(self).__name__} ({name})"

    # --- QuerySource (ewsgraph.contracts) -------------------------------------------------------

    @property
    def transport(self):
        return self.account.transport

    @property
    def mailbox(self) -> str:
        return self.account.primary_smtp_address

    @property
    def _path(self) -> str:
        return f"{self.account.mailbox_path}/mailFolders/{path_id(self.folder_id)}"

    @property
    def collection_path(self) -> str:
        return f"{self._path}/messages"

    @property
    def item_model(self):
        from ..items import Message

        return Message

    # --- requests -------------------------------------------------------------------------------

    @contextmanager
    def _folder_errors(self) -> Iterator[None]:
        """Turn Graph's 404 for a missing folder into ErrorFolderNotFound (exchangelib's class)."""
        try:
            yield
        except ErrorFolderNotFound:
            raise
        except ErrorItemNotFound as exc:
            if exc.code not in _MISSING_FOLDER_CODES:
                raise
            raise ErrorFolderNotFound(
                f"Folder {self._label()} does not exist in mailbox {self.mailbox}: {exc}",
                status=exc.status,
                code=exc.code,
                request_id=exc.request_id,
                headers=exc.headers,
                body=exc.body,
            ) from exc

    def _load(self) -> None:
        request = GraphRequest("GET", self._path, params={"$select": FOLDER_SELECT}, mailbox=self.mailbox)
        with self._folder_errors():
            response = self.transport.send(request)
        data = response.json if isinstance(response.json, dict) else {}
        old_parent_id = self._data.get("parentFolderId")
        local_name = self._data.get("displayName")
        self._data = dict(data)
        self._loaded = True
        if self._renamed:  # keep the unsaved name, as exchangelib keeps unsaved field values
            self._data["displayName"] = local_name
        if old_parent_id is not None and old_parent_id != self._data.get("parentFolderId"):
            self._parent = _UNKNOWN  # moved on the server since we last looked

    def _get(self, prop: str) -> Any:
        if prop not in self._data and not self._loaded and self._addressable:
            self._load()
        return self._data.get(prop)

    def refresh(self):
        """Fetch the folder's metadata again (exchangelib API). Returns self."""
        self._require_id("refresh()")
        self._load()
        return self

    # --- metadata (exchangelib names) -----------------------------------------------------------

    @property
    def id(self) -> str | None:
        """The id in EWS's form, as exchangelib gives it (fetched once for a well-known folder);
        Graph's form is the same id in another base64 alphabet (ewsgraph._ids)."""
        return to_ews(self._graph_id)

    @property
    def _graph_id(self) -> str | None:
        return self._get("id")

    @property
    def changekey(self) -> None:
        """Always None: Graph mailFolders have no changeKey, and nothing in ewsgraph needs one."""
        return None

    @property
    def name(self) -> str | None:
        return self._get("displayName")

    @name.setter
    def name(self, value: str) -> None:
        # Local only, as in exchangelib, until save()
        self._data["displayName"] = value
        self._renamed = True

    @property
    def total_count(self) -> int | None:
        return self._get("totalItemCount")

    @property
    def unread_count(self) -> int | None:
        return self._get("unreadItemCount")

    @property
    def child_folder_count(self) -> int | None:
        return self._get("childFolderCount")

    @property
    def parent_folder_id(self) -> str | None:
        """The parent folder's id in EWS's form (a str; exchangelib returns a ParentFolderId element)."""
        return to_ews(self._get("parentFolderId"))

    folder_class = _unsupported_field(
        "folder_class",
        "Graph's mailFolder resource has no folder class property in v1.0; ewsgraph does not read "
        "the PidTagContainerClass extended property yet.",
        graph_property="singleValueExtendedProperties (PidTagContainerClass, String 0x3613)",
    )
    permission_set = _unsupported_field(
        "permission_set", "Microsoft Graph v1.0 has no API for mail folder permissions."
    )
    effective_rights = _unsupported_field(
        "effective_rights", "Microsoft Graph v1.0 has no API for mail folder permissions."
    )

    @property
    def root(self):
        """The top of the folder tree: account.root (Graph's msgfolderroot)."""
        return self.account.root

    @property
    def parent(self):
        """The parent folder, or None at the top (msgfolderroot, which is account.root)."""
        if self._parent is _UNKNOWN:
            self._parent = self._find_parent()
        return self._parent

    @property
    def parts(self) -> list[BaseFolder]:
        """Folder objects from Graph's message folder root to this folder, inclusive."""
        parts = []
        folder: BaseFolder | None = self
        while folder is not None:
            parts.append(folder)
            folder = folder.parent
        parts.reverse()
        return parts

    @property
    def absolute(self) -> str:
        """exchangelib's path of the folder: ``/root/Top of Information Store/Inbox/Sub``.

        exchangelib's root (named "root") lies one level above msgfolderroot; Graph does not expose it,
        so the path starts with "/root" here as in exchangelib. Looks up each parent once (no request
        for folders that come from walk(), glob() or children)."""
        return "/root" + "".join(f"/{folder.name}" for folder in self.parts)

    def _find_parent(self):
        if self._is_msg_folder_root() or not self._addressable:
            return None
        parent_id = self._get("parentFolderId")
        if not parent_id:
            return None
        root = getattr(self.account, "msg_folder_root", None)
        if not isinstance(root, BaseFolder) or root is self:
            return Folder(self.account, parent_id)
        root_id = root._graph_id  # one GET per account: account.msg_folder_root is cached
        if root_id is not None and self._graph_id == root_id:
            return None  # this is msgfolderroot, addressed by its id
        if parent_id == root_id:
            return root
        return Folder(self.account, parent_id)

    # --- navigation -----------------------------------------------------------------------------

    def _child_folders(self, params: dict[str, str], limit: int | None = None) -> list[Folder]:
        request = GraphRequest("GET", f"{self._path}/childFolders", params=params, mailbox=self.mailbox)
        with self._folder_errors():
            rows = list(self.transport.paginate(request, limit=limit))
        return [Folder._from_graph(self.account, row, parent=self) for row in rows]

    @property
    def children(self) -> FolderCollection:
        """The direct child folders, all pages. One request (or more, by pages) on every access."""
        self._require_id("children")
        params = {"$select": FOLDER_SELECT, "$top": str(CHILDREN_PAGE_SIZE)}
        return FolderCollection(self.account, self._child_folders(params))

    def _children_named(self, name: Any, limit: int) -> list[Folder]:
        if not isinstance(name, str):
            raise TypeError(f"a folder name must be a str, not {type(name).__name__}")
        self._require_id(f"folder / {name!r}")
        params = {
            "$filter": f"displayName eq {odata_string(name)}",
            "$select": FOLDER_SELECT,
            "$top": str(limit),
        }
        return self._child_folders(params, limit=limit)

    def _not_found(self, name: str) -> ErrorFolderNotFound:
        # status is required by GraphHTTPError; 404 by convention: Graph answered 200 with no match.
        return ErrorFolderNotFound(f"No subfolder with name {name!r} in {self}", status=404)

    def _lookup(self, name: Any, limit: int) -> list[BaseFolder]:
        """Folders matching one path step: "..", ".", or a child's display name."""
        if name == "..":
            parent = self.parent
            if parent is None:
                raise ValueError("Already at top")
            return [parent]
        if name == ".":
            return [self]
        top = self._is_msg_folder_root() and isinstance(name, str)
        if top and name.casefold() in _MSG_FOLDER_ROOT_NAMES:
            return [self]  # exchangelib's root / "Top of Information Store"
        matches: list[BaseFolder] = list(self._children_named(name, limit))
        if not matches and top and (self.name or "").casefold() == name.casefold():
            return [self]  # the same step with a localized name of msgfolderroot
        return matches

    def __truediv__(self, other: str):
        """``folder / "Name"``: the child folder with that display name (exchangelib API).

        As in exchangelib: ".." is the parent (ValueError "Already at top" at the root), "." is the
        folder itself, and with several matches the first one wins. Exchange keeps sibling names
        unique, so several matches do not happen in practice. ``account.root / "Top of Information
        Store"`` is account.root itself (see _MSG_FOLDER_ROOT_NAMES).
        """
        matches = self._lookup(other, limit=1)
        if not matches:
            raise self._not_found(other)
        return matches[0]

    def __floordiv__(self, other: str):
        """``folder // "Name"``: like ``/`` but MultipleObjectsReturned if several folders match.

        exchangelib refuses ``// ".."`` (it has no folder cache there); ewsgraph returns the parent,
        which it can always look up.
        """
        matches = self._lookup(other, limit=2)
        if not matches:
            raise self._not_found(other)
        if len(matches) > 1:
            raise MultipleObjectsReturned(f"Expected result length 1, but got {matches}")
        return matches[0]

    # --- item queries (exchangelib API), delegated to ewsgraph.query.QuerySet --------------------

    def all(self):
        from ..query import QuerySet

        self._require_id("all()")
        return QuerySet(self)

    def none(self):
        """An empty QuerySet (exchangelib API): iterating it, count() and exists() send nothing."""
        return self.all()[:0]

    def filter(self, *args: Any, **kwargs: Any):
        return self.all().filter(*args, **kwargs)

    def exclude(self, *args: Any, **kwargs: Any):
        return self.all().exclude(*args, **kwargs)

    def get(self, *args: Any, **kwargs: Any):
        return self.all().get(*args, **kwargs)

    def order_by(self, *fields: str):
        return self.all().order_by(*fields)

    def only(self, *fields: str):
        return self.all().only(*fields)

    def test_access(self) -> bool:
        """Read one message to check access (exchangelib API). Raises on failure, else True."""
        self.all().exists()
        return True

    # --- the folder tree (exchangelib API) ------------------------------------------------------

    def _hierarchy(self, operation: str):
        from ._hierarchy import _Hierarchy

        self._require_id(operation)
        self.id  # noqa: B018  (a well-known folder looks its id up first: a missing one fails early)
        hierarchy = _Hierarchy(self.account)
        hierarchy.check_exists(self)
        return hierarchy

    def walk(self) -> FolderCollection:
        """Every mail folder below this one, at any depth, each before its subfolders (exchangelib
        API). One listing of the mailbox's folder tree (GET mailFolders/delta, a few pages), not a
        request per folder. Mail folders only: calendars, contacts, tasks and notes are not Graph
        mailFolders, so they are not in the result (exchangelib returns them too)."""
        return FolderCollection(self.account, self._hierarchy("walk()").walk(self))

    def glob(self, pattern: str) -> FolderCollection:
        """Mail folders whose path below this folder matches `pattern` (exchangelib API): parts are
        separated by "/", matched with fnmatch ("*", "?", "[...]"), case-insensitive; "**" matches a
        folder at any depth by its name, ".." is the parent and a leading "/" starts at the root.
        ValueError("Already at top") for ".." at the root, as in exchangelib."""
        if not isinstance(pattern, str):
            raise TypeError(f"pattern must be a str, not {type(pattern).__name__}")
        hierarchy = self._hierarchy("glob()")
        return FolderCollection(self.account, hierarchy.glob(self, pattern))

    def tree(self) -> str:
        """The folder and its mail subfolders as text, as exchangelib draws it::

            Inbox
            ├── Projects
            │   └── 2026
            └── Receipts
        """
        return self._hierarchy("tree()").tree(self)

    # --- creating, renaming, moving, deleting (exchangelib API) -----------------------------------

    def save(self, update_fields: Any = None):
        """Create the folder under its parent (when it has no id yet) or save a new name (exchangelib
        API). Returns self. Graph can change only the name of a mail folder; ``ErrorFolderExists``
        when the parent already has a folder with this name."""
        if not self._addressable:
            if update_fields:
                raise ValueError("'update_fields' is only valid for updates")
            return self._create()
        fields = [update_fields] if isinstance(update_fields, str) else list(update_fields or ["name"])
        other = sorted(set(fields) - {"name"})
        if other:
            raise UnsupportedFeature(
                f"Saving folder fields {other} is not supported: Graph can change only the name of a "
                "mail folder.",
                reason="Graph's mailFolder resource has displayName as its only writable property.",
                replacement="folder.name = ...; folder.save()",
            )
        if not (self._renamed or update_fields):
            return self  # nothing changed; Graph refuses a no-op rename of a well-known folder
        name = self._data.get("displayName")
        if not isinstance(name, str) or not name:
            raise ValueError("A folder needs a name to be saved")
        request = GraphRequest(
            "PATCH", self._path, params={"$select": FOLDER_SELECT}, json={"displayName": name},
            mailbox=self.mailbox,
        )
        with self._folder_errors(), self._name_taken(name):
            response = self.transport.send(request)
        self._take(response.json)
        return self

    def _create(self):
        parent = self._parent
        if parent is _UNKNOWN or parent is None:
            raise ValueError("A new Folder needs a parent to be saved: Folder(parent=..., name=...)")
        if not isinstance(parent, BaseFolder):
            raise UnsupportedFeature(
                f"Creating a mail folder under {parent} is not supported: Graph keeps calendars and "
                "mail folders apart.",
                reason="Graph creates mail folders under mail folders only "
                "(POST mailFolders/{id}/childFolders).",
                replacement="Calendar(parent=account.calendar, name=...) for a calendar",
            )
        parent._require_id("creating a subfolder")
        name = self._data.get("displayName")
        if not isinstance(name, str) or not name:
            raise ValueError("A Folder needs a name to be saved: Folder(parent=..., name=...)")
        request = GraphRequest(
            "POST", f"{parent._path}/childFolders", json={"displayName": name}, mailbox=self.mailbox
        )
        with parent._folder_errors(), self._name_taken(name, parent):
            response = self.transport.send(request)
        data = response.json if isinstance(response.json, dict) else {}
        if not isinstance(data.get("id"), str):
            raise ValueError("Graph created the folder but returned no id")
        self._set_id(data["id"])
        self._take(data)
        return self

    def _set_id(self, folder_id: str | None) -> None:
        raise UnsupportedFeature(f"{type(self).__name__} has a fixed address")

    def _take(self, data: Any) -> None:
        """The folder as Graph returned it after a write."""
        if isinstance(data, dict):
            self._data.update({k: v for k, v in data.items() if not k.startswith("@")})
        self._renamed = False

    @contextmanager
    def _name_taken(self, name: str | None, parent: BaseFolder | None = None) -> Iterator[None]:
        try:
            yield
        except GraphHTTPError as exc:
            if exc.status != 409 and exc.code != "ErrorFolderExists":
                raise
            where = parent if parent is not None else self.parent
            what = f"A folder named {name!r}" if name else "A folder with this name"
            raise ErrorFolderExists(
                f"{what} already exists in {where}: {exc}",
                status=exc.status, code=exc.code, request_id=exc.request_id, headers=exc.headers,
                body=exc.body,
            ) from exc

    def move(self, to_folder: BaseFolder) -> None:
        """Move the folder, with its items and subfolders, under `to_folder` (exchangelib API).
        The folder keeps its id (Graph, checked on the test tenant)."""
        self._require_id("move()")
        if not isinstance(to_folder, BaseFolder):
            raise TypeError(f"to_folder must be a mail folder, not {type(to_folder).__name__}")
        to_folder._require_id("move() target")
        request = GraphRequest(
            "POST", f"{self._path}/move", json={"destinationId": to_folder.folder_id}, mailbox=self.mailbox
        )
        with self._folder_errors(), self._name_taken(self._data.get("displayName"), to_folder):
            response = self.transport.send(request)
        data = response.json if isinstance(response.json, dict) else {}
        if isinstance(data.get("id"), str) and self._addressable and data["id"] != self._graph_id:
            self._set_id(data["id"])
        self._take(data)
        self._parent = to_folder

    def delete(self, delete_type: str = HARD_DELETE) -> None:
        """Delete the folder with its items and subfolders (exchangelib API).

        HARD_DELETE (exchangelib's default): gone for good (``POST permanentDelete``). SOFT_DELETE:
        to Recoverable Items (``DELETE``), where an admin can still restore it. MOVE_TO_DELETED_ITEMS:
        moved under Deleted Items. Afterwards the folder has no id, as in exchangelib."""
        self._require_id("delete()")
        if delete_type == HARD_DELETE:
            request = GraphRequest("POST", f"{self._path}/permanentDelete", mailbox=self.mailbox)
        elif delete_type == SOFT_DELETE:
            request = GraphRequest("DELETE", self._path, mailbox=self.mailbox)
        elif delete_type == MOVE_TO_DELETED_ITEMS:
            request = GraphRequest(
                "POST", f"{self._path}/move", json={"destinationId": "deleteditems"}, mailbox=self.mailbox
            )
        else:
            raise ValueError(
                f"delete_type must be HARD_DELETE, SOFT_DELETE or MOVE_TO_DELETED_ITEMS, not {delete_type!r}"
            )
        with self._folder_errors():
            self.transport.send(request)
        self._set_id(None)

    # --- not in v0.1: UnsupportedFeature before any request -----------------------------------

    empty = _not_in_v01(
        "empty", None, "Graph has no call that empties a folder; ewsgraph v0.1 does not emulate it.",
        "delete the messages: for m in folder.all(): m.delete()",
    )
    wipe = _not_in_v01("wipe", None, "Graph has no call that empties a folder tree.")
    people = _not_in_v01("people", None, "FindPeople has no Microsoft Graph mailbox equivalent in v0.1.")
    def sync_items(self, sync_state: Any = None, only_fields: Any = None, ignore: Any = None,
                   max_changes_returned: Any = None, sync_scope: Any = None) -> Iterator[tuple[str, Any]]:
        """exchangelib's sync_items(): (change_type, item) pairs since `sync_state` (or since the start),
        on Graph's messages/delta. Once used up, self.item_sync_state holds the new state. See
        ewsgraph._sync."""
        from .._sync import sync_items

        self._require_id("sync_items()")
        return sync_items(self, sync_state or self.item_sync_state, only_fields, ignore, max_changes_returned,
                          sync_scope)

    def sync_hierarchy(self, sync_state: Any = None, only_fields: Any = None) -> Iterator[tuple[str, Any]]:
        """exchangelib's sync_hierarchy(): (change_type, folder) pairs for the mail folders below this
        one, on Graph's mailFolders/delta. Once used up, self.folder_sync_state holds the new state."""
        from .._sync import sync_hierarchy

        self._require_id("sync_hierarchy()")
        return sync_hierarchy(self, sync_state or self.folder_sync_state, only_fields)
    subscribe_to_pull = _not_in_v01("subscribe_to_pull", None, _NO_SUBSCRIPTIONS)
    subscribe_to_streaming = _not_in_v01("subscribe_to_streaming", None, _NO_SUBSCRIPTIONS)


class WellKnownFolder(BaseFolder):
    """A folder addressed by Graph's well-known name ("inbox", "sentitems", "msgfolderroot" ...).

    Metadata (id, name, counts) is fetched on first access: one GET, again on refresh().
    """

    def __init__(self, account: Any, well_known_name: str):
        if not isinstance(well_known_name, str) or not well_known_name:
            raise ValueError(f"well_known_name must be a non-empty str, not {well_known_name!r}")
        super().__init__(account)
        self.well_known_name = well_known_name

    def __repr__(self) -> str:
        return f"WellKnownFolder({self.well_known_name!r})"

    @property
    def folder_id(self) -> str:
        return self.well_known_name

    def _is_msg_folder_root(self) -> bool:
        return self.well_known_name.lower() == MSG_FOLDER_ROOT


class RootOfHierarchy(WellKnownFolder):
    """exchangelib's base class of account.root. In ewsgraph the root is Graph's top folder,
    msgfolderroot ("Top of Information Store"): exchangelib's Root one level above it holds system
    folders that Graph does not expose."""

    def __init__(self, account: Any, well_known_name: str = MSG_FOLDER_ROOT):
        super().__init__(account, well_known_name)

    # repr and str stay WellKnownFolder's: the class is for isinstance checks, not a new kind of folder
    def __repr__(self) -> str:
        return f"WellKnownFolder({self.well_known_name!r})"

    def __str__(self) -> str:
        return "WellKnownFolder" + super().__str__().removeprefix(type(self).__name__)

    @classmethod
    def get_distinguished(cls, account: Any) -> RootOfHierarchy:
        return account.root

    def get_folder(self, folder: Any) -> Folder | None:
        """exchangelib's root.get_folder(folder): the folder with that id in this mailbox, read from Graph,
        or None when there is none (exchangelib looks in its folder cache; ewsgraph has no cache)."""
        folder_id = getattr(folder, "id", None) or (folder if isinstance(folder, str) else None)
        if not folder_id:
            raise ValueError("'folder' must have an ID")
        found = Folder(self.account, str(folder_id))
        try:
            found.refresh()
        except ErrorFolderNotFound:
            return None
        return found


class Folder(BaseFolder):
    """A mail folder addressed by its id (EWS's form or Graph's: ewsgraph._ids).

    ``Folder(account, folder_id)``, or exchangelib's keywords: ``Folder(root=account.root, id=...)``,
    ``Folder(parent=account.inbox, name="New")``. A folder without an id was never saved; it can
    only be saved. An id stored by an exchangelib program works as it is: Graph's ids are EWS's in
    another base64 alphabet.
    """

    def __init__(
        self,
        account: Any = None,
        folder_id: str | None = None,
        *,
        parent: Any = None,
        root: Any = None,
        name: str | None = None,
        **kwargs: Any,
    ):
        exchangelib_id = kwargs.pop("id", None)
        kwargs.pop("changekey", None)  # Graph mailFolders have no changeKey
        folder_class = kwargs.pop("folder_class", None)
        if folder_class is not None and folder_class != _MAIL_FOLDER_CLASS:
            raise UnsupportedFeature(
                f"Folder(folder_class={folder_class!r}) is not supported: ewsgraph's Folder is a mail "
                "folder (IPF.Note).",
                reason="Graph keeps mail folders, calendars and contact folders in separate resources.",
                replacement="Calendar(parent=account.calendar, name=...) for a calendar",
            )
        if kwargs:
            raise TypeError(f"Folder() got unexpected keyword arguments: {', '.join(sorted(kwargs))}")
        if exchangelib_id is not None:
            if folder_id is not None and folder_id != exchangelib_id:
                raise ValueError("pass the folder id once: folder_id and id differ")
            folder_id = exchangelib_id
        if folder_id is not None and (not isinstance(folder_id, str) or not folder_id):
            raise ValueError(f"folder_id must be a non-empty str, not {folder_id!r}")
        if account is None:
            account = getattr(parent, "account", None) or getattr(root, "account", None)
        if account is None and folder_id is None:
            raise ValueError("Folder needs an account: Folder(account, folder_id), or parent= / root=")
        # exchangelib's Folder(id=...) alone is a reference to look up (root.get_folder()); it has no account
        super().__init__(account, parent=_UNKNOWN if parent is None else parent)
        self._folder_id = to_graph(folder_id)  # Graph's form inside; an EWS-form id works too
        if name is not None:
            self._data["displayName"] = name
            self._renamed = folder_id is not None  # Folder(account, id, name="New").save() renames

    @classmethod
    def _from_graph(cls, account: Any, data: Mapping[str, Any], *, parent: Any = None) -> Folder:
        """A Folder from a Graph mailFolder object (all of FOLDER_SELECT present)."""
        folder_id = data.get("id")
        if not isinstance(folder_id, str) or not folder_id:
            raise ValueError("Graph returned a mailFolder without an id")
        folder = cls(account, folder_id, parent=parent)
        folder._data = dict(data)
        folder._loaded = True
        return folder

    def __repr__(self) -> str:
        name = self._data.get("displayName")
        parts = [f"id={self.id!r}"] if self._folder_id else []
        if name is not None:
            parts.append(f"name={name!r}")
        return f"Folder({', '.join(parts)})"

    @property
    def folder_id(self) -> str:
        if self._folder_id is None:
            self._require_id("folder_id")  # raises: never saved
        return self._folder_id

    @property
    def id(self) -> str | None:
        return to_ews(self._folder_id)

    @property
    def _graph_id(self) -> str | None:
        return self._folder_id

    @property
    def _addressable(self) -> bool:
        return self._folder_id is not None

    def _set_id(self, folder_id: str | None) -> None:
        folder_id = to_graph(folder_id)
        self._folder_id = folder_id
        if folder_id is None:
            self._data.pop("id", None)
            self._loaded = False
        else:
            self._data["id"] = folder_id


class FolderCollection:
    """Several folders (exchangelib name), e.g. ``folder.children``. Iterable, with len().

    Item queries work on a collection of exactly one folder. Graph lists the messages of one
    mailFolder per request, so a search over several folders is not in v0.1.
    """

    def __init__(self, account: Any, folders: Iterable[BaseFolder]):
        self.account = account
        self._folders = tuple(folders)

    @property
    def folders(self) -> tuple[BaseFolder, ...]:
        return self._folders

    def __len__(self) -> int:
        return len(self._folders)

    def __iter__(self) -> Iterator[BaseFolder]:
        return iter(self._folders)

    def __repr__(self) -> str:
        return f"FolderCollection({list(self._folders)!r})"

    def sync_items(self, sync_state: Any = None, only_fields: Any = None, ignore: Any = None,
                   max_changes_returned: Any = None, sync_scope: Any = None) -> Iterator[tuple[str, Any]]:
        """exchangelib's FolderCollection.sync_items(): the folder's sync_items(); one folder only."""
        return self._single("sync_items()").sync_items(sync_state, only_fields, ignore, max_changes_returned,
                                                       sync_scope)

    def sync_hierarchy(self, sync_state: Any = None, only_fields: Any = None) -> Iterator[tuple[str, Any]]:
        return self._single("sync_hierarchy()").sync_hierarchy(sync_state, only_fields)

    def find_folders(
        self, q: Any = None, shape: Any = None, depth: str | None = None, additional_fields: Any = None,
        page_size: int | None = None, max_items: int | None = None, offset: int = 0,
    ) -> Iterator[BaseFolder]:
        """exchangelib's find_folders(): the subfolders of these folders, the whole tree below by
        default (depth=SHALLOW: the children). shape, additional_fields and page_size are accepted:
        Graph returns a folder's fields together. See ewsgraph.folders.queryset."""
        from itertools import islice

        from .queryset import FolderQuerySet

        if q is not None and (getattr(q, "children", None) or getattr(q, "conditions", None)):
            raise UnsupportedFeature(
                "find_folders(q=...) with a restriction is not supported by ewsgraph",
                reason="folder lookups are checked by ewsgraph, keyword by keyword",
                replacement="SingleFolderQuerySet(account, folder).filter(name__startswith=...)",
            )
        query = FolderQuerySet(self)
        if depth is not None:
            query = query.depth(depth)
        stop = None if max_items is None else offset + max_items
        return islice(iter(query), offset, stop)

    def resolve(self) -> Iterator[BaseFolder]:
        """exchangelib's resolve(): each folder of the collection, read from Graph."""
        for folder in self._folders:
            folder.refresh()
            yield folder

    def _single(self, operation: str) -> BaseFolder:
        if len(self._folders) == 1:
            return self._folders[0]
        raise UnsupportedFeature(
            f"FolderCollection.{operation} over {len(self._folders)} folders is not supported by "
            "ewsgraph v0.1.",
            reason="Graph lists the messages of one mailFolder per request; ewsgraph v0.1 does not "
            "merge the results of several folders.",
            replacement="query each folder: [m for f in collection for m in f.filter(...)]",
        )

    def all(self):
        return self._single("all()").all()

    def none(self):
        return self._single("none()").none()

    def filter(self, *args: Any, **kwargs: Any):
        return self._single("filter()").filter(*args, **kwargs)

    def exclude(self, *args: Any, **kwargs: Any):
        return self._single("exclude()").exclude(*args, **kwargs)

    def get(self, *args: Any, **kwargs: Any):
        return self._single("get()").get(*args, **kwargs)

    def people(self):
        return self._single("people()").people()


from .calendar import Calendar, CalendarFolder  # noqa: E402  (exchangelib.folders.Calendar)
from .contacts import Contacts, ContactsFolder  # noqa: E402  (exchangelib.folders.Contacts)
from .tasks import Tasks, TasksFolder  # noqa: E402,F811  (exchangelib.folders.Tasks: To Do lists)

__all__ += ["Calendar", "CalendarFolder", "Contacts", "ContactsFolder", "Tasks", "TasksFolder"]

# exchangelib's other folder classes, for imports, type hints and isinstance() (see known.py)
from ..properties import DistinguishedFolderId, FolderId  # noqa: E402  (exchangelib.folders names)
from . import known as _known  # noqa: E402
from .known import *  # noqa: E402, F403
from .queryset import (  # noqa: E402
    DEEP,
    FOLDER_TRAVERSAL_CHOICES,
    SHALLOW,
    SOFT_DELETED,
    FolderQuerySet,
    SingleFolderQuerySet,
)

__all__ += [*_known.__all__, "DEEP", "FOLDER_TRAVERSAL_CHOICES", "SHALLOW", "SOFT_DELETED",
            "DistinguishedFolderId", "FolderId", "FolderQuerySet", "SingleFolderQuerySet"]
