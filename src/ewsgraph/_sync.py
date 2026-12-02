"""exchangelib's folder.sync_items() and folder.sync_hierarchy() on Graph's delta queries.

``sync_items`` yields exchangelib's (change_type, item) pairs: ("create", item), ("update", item),
("delete", ItemId) and ("read_flag_change", (ItemId, is_read)); after the generator is used up,
``folder.item_sync_state`` holds the new state (``folder_sync_state`` for sync_hierarchy).

Graph (``GET .../messages/delta``, ``.../contacts/delta``, ``mailFolders/delta``) says which items
changed, but not whether one is new: a copied or moved-in message keeps its createdDateTime, so time
cannot tell either (test tenant, 15.11.2026). EWS knows, because its sync state remembers the folder's
items. ewsgraph's sync state does the same: next to Graph's deltaLink it keeps a 4-byte hash of every
item id it has reported, so an id not seen before is "create" and a known one "update". It grows by
about 5 characters per item in the folder (50 KB for 10 000 items). A change of the read flag alone
comes from Graph as a short row with only the id and isRead: that is "read_flag_change", as in EWS.

The state is ewsgraph's own (prefix ``ewsgraph-sync-1:``). One made by exchangelib over EWS cannot
continue on Graph: start again with sync_state=None, which reports every item as "create", as EWS's
first sync does.
"""

from __future__ import annotations

import base64
import hashlib
import struct
import zlib
from collections.abc import Iterator
from typing import Any

from . import _ids
from .contracts import GraphRequest
from .errors import UnsupportedFeature

STATE_PREFIX = "ewsgraph-sync-1:"
SYNC_SCOPES = ("NormalItems", "NormalAndAssociatedItems")
DEFAULT_PAGE = 100  # exchangelib's max_changes_returned default
HIERARCHY_PAGE = 250
# a read-flag-only change: Graph sends just these keys (test tenant, 15.11.2026)
_READ_FLAG_KEYS = frozenset({"@odata.type", "@odata.etag", "id", "isRead", "parentFolderId", "changeKey"})


# --- the sync state -------------------------------------------------------------------------------------


def _hash(item_id: str) -> int:
    """4 bytes of an id in EWS's form, so either form of one id gives the same hash."""
    return int.from_bytes(hashlib.blake2b(_ids.to_ews(item_id).encode(), digest_size=4).digest(), "big")


def encode_state(link: str, known: dict[int, int]) -> str:
    """deltaLink, then the known ids' hashes (with the parent's hash for folders, else 0)."""
    raw = link.encode()
    body = struct.pack(">I", len(raw)) + raw
    body += b"".join(struct.pack(">II", key, value) for key, value in sorted(known.items()))
    return STATE_PREFIX + base64.urlsafe_b64encode(zlib.compress(body, 9)).decode()


def decode_state(state: str, what: str) -> tuple[str, dict[int, int]]:
    if not isinstance(state, str) or not state.startswith(STATE_PREFIX):
        raise ValueError(
            f"{what}: this sync state was not made by ewsgraph (an exchangelib sync state belongs to EWS "
            "and cannot continue on Microsoft Graph). Start again with sync_state=None: the first sync "
            "reports every item as 'create', as EWS's first sync does."
        )
    try:
        body = zlib.decompress(base64.urlsafe_b64decode(state[len(STATE_PREFIX) :]))
        (size,) = struct.unpack(">I", body[:4])
        link = body[4 : 4 + size].decode()
        rest = body[4 + size :]
        known = dict(struct.iter_unpack(">II", rest))
    except (ValueError, struct.error, zlib.error) as exc:
        raise ValueError(f"{what}: the sync state is damaged: {exc}") from exc
    return link, known


# --- items ----------------------------------------------------------------------------------------------


def _target(folder: Any) -> tuple[str, type]:
    """The delta path and the item model of a folder."""
    from .folders import BaseFolder
    from .folders.contacts import ContactsFolder
    from .folders.tasks import TasksFolder
    from .items import Contact, Message, Task

    if isinstance(folder, ContactsFolder):
        return f"{folder.contacts_path}/delta", Contact
    if isinstance(folder, TasksFolder):
        return f"{folder.tasks_path}/delta", Task
    if isinstance(folder, BaseFolder):
        return f"{folder._path}/messages/delta", Message
    name = type(folder).__name__
    raise UnsupportedFeature(
        f"{name}.sync_items() is not supported by ewsgraph: Graph v1.0 syncs events only through "
        "calendarView/delta, for a date window and with every occurrence expanded, which is not EWS's "
        "calendar sync.",
        reason="Graph v1.0 has no delta query for a calendar's items",
        replacement="calendar.view(start, end) with last_modified_time",
    )


def _select(model: type, only_fields: Any) -> tuple[str, list[str]]:
    """$select and the registered extended properties to read afterwards."""
    from .items import CHANGE_KEY, _extended
    from .query import _graph_properties

    extended = list(_extended.registered(model))
    if only_fields is None:
        props = list(model.default_select())
    else:
        names = [getattr(name, "field", name) for name in only_fields]
        props = [CHANGE_KEY]
        wanted = []
        for name in names:
            if not isinstance(name, str):
                raise ValueError(f"only_fields entries must be field names, not {name!r}")
            if name in extended:
                wanted.append(name)
                continue
            props.extend(_graph_properties(model, name))
        extended = wanted
    if model.MODEL_NAME == "Message":
        props.append("isRead")  # the value of a read_flag_change
    return ",".join(dict.fromkeys(props)), extended


def _send(account: Any, request: GraphRequest) -> dict:
    return account.transport.send(request).json or {}


def _pages(
    account: Any, path_or_link: str, select: str | None, page: int
) -> Iterator[tuple[list, str | None]]:
    """(rows, deltaLink) per page; the deltaLink comes with the last page."""
    headers = {"Prefer": f"odata.maxpagesize={page}"}
    params = {"$select": select} if select and not path_or_link.startswith("http") else {}
    request = GraphRequest(
        "GET", path_or_link, params=params, headers=headers, mailbox=account.primary_smtp_address
    )
    while True:
        body = _send(account, request)
        rows = body.get("value") or []
        link = body.get("@odata.nextLink")
        if link:
            yield rows, None
            request = GraphRequest("GET", link, headers=headers, mailbox=account.primary_smtp_address)
            continue
        yield rows, body.get("@odata.deltaLink")
        return


def _check(sync_scope: Any, max_changes_returned: Any) -> int:
    from .errors import InvalidEnumValue, InvalidTypeError

    if sync_scope is not None and sync_scope not in SYNC_SCOPES:
        raise InvalidEnumValue(f"'sync_scope' {sync_scope!r} must be one of {sorted(SYNC_SCOPES)}")
    if sync_scope == "NormalAndAssociatedItems":
        raise UnsupportedFeature(
            "sync_items(sync_scope='NormalAndAssociatedItems') is not supported by ewsgraph: Graph has no "
            "folder associated items (hidden configuration items).",
            reason="Graph does not expose folder associated items",
            replacement="sync_scope='NormalItems'",
        )
    if max_changes_returned is None:
        return DEFAULT_PAGE
    if not isinstance(max_changes_returned, int) or isinstance(max_changes_returned, bool):
        raise InvalidTypeError(
            f"'max_changes_returned' {max_changes_returned!r} must be of type <class 'int'>"
        )
    if max_changes_returned <= 0:
        raise ValueError(f"'max_changes_returned' {max_changes_returned} must be a positive integer")
    return max_changes_returned


def sync_items(
    folder: Any,
    sync_state: Any = None,
    only_fields: Any = None,
    ignore: Any = None,
    max_changes_returned: Any = None,
    sync_scope: Any = None,
) -> Iterator[tuple[str, Any]]:
    from .items import Message
    from .properties import ItemId

    page = _check(sync_scope, max_changes_returned)
    path, model = _target(folder)
    select, extended = _select(model, only_fields)
    if not getattr(folder, "odata_select", True):  # To Do refuses $select, also on delta
        select = None
    account = folder.account
    if sync_state:
        link, known = decode_state(sync_state, "sync_items()")
        start = link
    else:
        known, start = {}, path
    ignored = {_hash(getattr(i, "id", i)) for i in (ignore or ())}
    final_link = None
    for rows, link in _pages(account, start, select, page):
        final_link = link or final_link
        changes: list[tuple[str, Any]] = []
        for row in rows:
            item_id = row.get("id")
            if not isinstance(item_id, str):
                continue
            key = _hash(item_id)
            if "@removed" in row:
                if key in known:
                    del known[key]
                if key not in ignored:
                    changes.append(("delete", ItemId(_ids.to_ews(item_id))))
                continue
            minimal = set(row) <= _READ_FLAG_KEYS
            if minimal and key in known and model is Message:
                if key not in ignored:
                    changes.append(("read_flag_change", (ItemId(_ids.to_ews(item_id)), row.get("isRead"))))
                continue
            if minimal:  # an item first seen through a short row: read it whole
                row = _send(
                    account,
                    GraphRequest(
                        "GET",
                        f"{path.rsplit('/', 1)[0]}/{_ids.path_id(item_id)}",
                        params={"$select": select} if select else {},
                        mailbox=account.primary_smtp_address,
                    ),
                )
            change = "update" if key in known else "create"
            known[key] = 0
            if key in ignored:
                continue
            changes.append((change, model.from_graph(row, account=account, folder=folder)))
        if extended:
            _read_extended(
                account, [item for kind, item in changes if kind in ("create", "update")], extended
            )
        if model.MODEL_NAME == "Task":
            _read_task_mapi(
                folder, [item for kind, item in changes if kind in ("create", "update")], only_fields
            )
        yield from changes
    if final_link:
        folder.item_sync_state = encode_state(final_link, known)


def _read_extended(account: Any, items: list[Any], names: list[str]) -> None:
    """Registered extended properties: Graph's delta has no $expand, so they come in one $batch."""
    from ._bulk import fetch

    if not items:
        return
    fetched = fetch(account, [(i.id, None) for i in items], only_fields=names)
    for item, full in zip(items, fetched, strict=True):
        if isinstance(full, BaseException):
            raise full
        for name in names:
            setattr(item, name, getattr(full, name))
            item._loaded = item._loaded | {name}


def _read_task_mapi(folder: Any, items: list[Any], only_fields: Any) -> None:
    """A task's Outlook fields (percent_complete...) come through $expand, which To Do's delta does not
    take: one GET per changed task, only when those fields are wanted."""
    from .items._task import MAPI, expand_param

    names = None if only_fields is None else [n for n in only_fields if n in MAPI]
    if not items or names == []:
        return
    params = {"$expand": expand_param(names)}
    for item in items:
        data = _send(
            folder.account,
            GraphRequest(
                "GET",
                f"{folder.tasks_path}/{_ids.path_id(item.id)}",
                params=params,
                mailbox=folder.account.primary_smtp_address,
            ),
        )
        fresh = type(item).from_graph(data, account=folder.account, folder=folder)
        for name in names or MAPI:
            setattr(item, name, getattr(fresh, name))
        item._loaded = item._loaded | set(names or MAPI)
        item._remember()


# --- folders --------------------------------------------------------------------------------------------


def sync_hierarchy(folder: Any, sync_state: Any = None, only_fields: Any = None) -> Iterator[tuple[str, Any]]:
    """The mail folders below `folder`: ("create" | "update", Folder) and ("delete", FolderId).

    Graph's mailFolders/delta covers the whole mailbox; the state keeps each known folder's parent, so a
    folder that moves out from under `folder` is "delete" and one that moves in is "create", as in EWS."""
    from .folders import FOLDER_SELECT, BaseFolder, Folder
    from .folders.contacts import ContactsFolder
    from .properties import FolderId

    if isinstance(folder, ContactsFolder) or not isinstance(folder, BaseFolder):
        raise UnsupportedFeature(
            f"{type(folder).__name__}.sync_hierarchy() is not supported by ewsgraph: it syncs mail folders "
            "(Graph's mailFolders/delta).",
            reason="ewsgraph syncs the mail folder hierarchy only",
            replacement="account.root.sync_hierarchy()",
        )
    if only_fields is not None:
        for name in only_fields:
            if not isinstance(getattr(name, "field", name), str):
                raise ValueError(f"only_fields entries must be field names, not {name!r}")
    account = folder.account
    whole = folder._is_msg_folder_root()
    root_id = None if whole else folder._graph_id  # a well-known folder's id takes one GET
    root_key = _hash(root_id) if root_id else None
    path = f"{account.mailbox_path}/mailFolders/delta"
    if sync_state:
        link, known = decode_state(sync_state, "sync_hierarchy()")
        start = link
    else:
        known, start = {}, path
    rows: list[dict] = []
    final_link = None
    for page_rows, link in _pages(account, start, FOLDER_SELECT, HIERARCHY_PAGE):
        rows.extend(page_rows)
        final_link = link or final_link
    # parents of everything known, then this round's moves, to decide what lies below `folder`
    parents = dict(known)
    for row in rows:
        if isinstance(row.get("id"), str) and "@removed" not in row:
            parents[_hash(row["id"])] = _hash(row["parentFolderId"]) if row.get("parentFolderId") else 0

    def below(key: int) -> bool:
        if whole:
            return True
        seen = set()
        while key in parents and key not in seen:
            seen.add(key)
            key = parents[key]
            if key == root_key:
                return True
        return False

    for row in rows:
        folder_id = row.get("id")
        if not isinstance(folder_id, str):
            continue
        key = _hash(folder_id)
        was = key in known
        if "@removed" in row:
            known.pop(key, None)
            parents.pop(key, None)
            if was:
                yield "delete", FolderId(_ids.to_ews(folder_id))
            continue
        if not below(key):
            if was:  # moved out from under `folder`
                del known[key]
                yield "delete", FolderId(_ids.to_ews(folder_id))
            continue
        known[key] = parents[key]
        yield ("update" if was else "create"), Folder._from_graph(account, row, parent=None)
    if final_link:
        folder.folder_sync_state = encode_state(final_link, known)
