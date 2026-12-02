"""account.tasks: the mailbox's Microsoft To Do lists, as exchangelib's Tasks folders.

The default To Do list ("Tasks", wellknownListName defaultList) is EWS's Tasks folder, with the same id
in Graph's base64 alphabet; the other To Do lists are its children here (EWS shows them as task
folders). Items are Task (items/_task.py), at /todo/lists/{id}/tasks.

What Graph's To Do API takes (test tenant, 15.11.2026), as flags for the query compiler: $filter with
eq, ne, startswith, contains, and, or, categories/any(), date bounds on dueDateTime/dateTime; $orderby on
importance, status, the dates, not on the title; $top and $skip. It refuses $select (400), not() (400)
and a filter on isReminderOn or the body, and returns no @odata.count.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any
from urllib.parse import quote

from .._ids import to_ews, to_graph
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, ErrorFolderNotFound, UnsupportedFeature

__all__ = ["Tasks", "TasksFolder"]

READ = "Tasks.Read.All"
WRITE = "Tasks.ReadWrite.All"
DEFAULT_LIST = "defaultList"


class TasksFolder:
    """exchangelib's Tasks folder: ``account.tasks`` (the default To Do list), another To Do list
    (``account.tasks.children``, ``account.tasks / "Name"``), or ``Tasks(parent=account.tasks, name=...)``
    before save()."""

    folder_class = "IPF.Task"
    DISTINGUISHED_FOLDER_ID = "tasks"
    # QuerySource flags (ewsgraph.query): what Graph's To Do API takes
    orderby_needs_filter = False
    odata_not = False
    odata_body = False
    odata_list_exists = False
    odata_search = False
    odata_select = False
    odata_count = False

    def __init__(
        self,
        account: Any = None,
        folder_id: str | None = None,
        *,
        parent: Any = None,
        name: str | None = None,
        **kwargs: Any,
    ):
        exchangelib_id = kwargs.pop("id", None)
        kwargs.pop("changekey", None)
        kwargs.pop("root", None)
        if kwargs:
            raise TypeError(f"Tasks() got unexpected keyword arguments: {', '.join(sorted(kwargs))}")
        if account is None:
            account = getattr(parent, "account", None)
        if account is None:
            raise ValueError("Tasks needs an account: Tasks(parent=account.tasks, name=...)")
        self.account = account
        self._list_id = to_graph(folder_id or exchangelib_id)
        self._parent = parent
        self._default = self._list_id is None and parent is None and name is None
        self._data: dict[str, Any] = {}
        self.item_sync_state: str | None = None
        self.folder_sync_state: str | None = None
        if name is not None:
            self._data["displayName"] = name

    @classmethod
    def _from_graph(cls, account: Any, data: Mapping[str, Any], parent: Any) -> TasksFolder:
        folder = cls(account, data["id"], parent=parent)
        folder._data = dict(data)
        return folder

    def __repr__(self) -> str:
        if self._default:
            return "TasksFolder('tasks')"
        return f"TasksFolder(id={self._list_id!r}, name={self._data.get('displayName')!r})"

    def __str__(self) -> str:
        label = self._data.get("displayName") or ("tasks" if self._default else self._list_id)
        return f"Tasks ({label})"

    def __eq__(self, other: Any) -> bool:
        if not isinstance(other, TasksFolder) or other.account is not self.account:
            return NotImplemented
        if self._default and other._default:
            return True
        return self._graph_id == other._graph_id

    __hash__ = object.__hash__

    # --- Graph ----------------------------------------------------------------------------------

    def _send(self, method: str, path: str, *, params: Any = None, json: Any = None, write: bool = False):
        try:
            return self.account.transport.send(
                GraphRequest(method, path, params=params or {}, json=json, mailbox=self.mailbox)
            )
        except ErrorAccessDenied as exc:
            from ..items._permissions import missing_permission

            raise missing_permission(exc, WRITE if write else READ, self.account) from exc

    def _lists(self) -> list[dict]:
        request = GraphRequest("GET", f"{self.account.mailbox_path}/todo/lists", mailbox=self.mailbox)
        try:
            return list(self.account.transport.paginate(request))
        except ErrorAccessDenied as exc:
            from ..items._permissions import missing_permission

            raise missing_permission(exc, READ, self.account) from exc

    @property
    def _graph_id(self) -> str | None:
        if self._list_id is None and self._default:
            for row in self._lists():
                if row.get("wellknownListName") == DEFAULT_LIST:
                    self._list_id, self._data = row["id"], dict(row)
                    break
            else:
                raise ErrorFolderNotFound("The mailbox has no default To Do list")
        return self._list_id

    @property
    def _path(self) -> str:
        if self._graph_id is None:
            raise ValueError("This Tasks folder has no id because it was never saved: save() it first")
        return f"{self.account.mailbox_path}/todo/lists/{quote(self._graph_id, safe='')}"

    @property
    def tasks_path(self) -> str:
        """Where this list's tasks are listed and created."""
        return f"{self._path}/tasks"

    # --- QuerySource (ewsgraph.contracts) -------------------------------------------------------

    @property
    def transport(self):
        return self.account.transport

    @property
    def mailbox(self) -> str:
        return self.account.primary_smtp_address

    @property
    def item_model(self):
        from ..items import Task

        return Task

    @property
    def base_params(self) -> Mapping[str, str]:
        return {}

    @property
    def collection_path(self) -> str:
        return self.tasks_path

    # --- folder data ----------------------------------------------------------------------------

    def refresh(self) -> TasksFolder:
        self._data = dict(self._send("GET", self._path).json or {})
        return self

    @property
    def id(self) -> str | None:
        """The id in EWS's form: the default list's is EWS's Tasks folder id (ewsgraph._ids)."""
        return to_ews(self._graph_id) if (self._list_id or self._default) else None

    @property
    def changekey(self) -> None:
        return None

    @property
    def name(self) -> str | None:
        if "displayName" not in self._data and (self._list_id or self._default):
            if self._default:
                self._graph_id  # noqa: B018  (reads the lists, with the default's name)
            else:
                self.refresh()
        return self._data.get("displayName")

    @name.setter
    def name(self, value: str) -> None:
        self._data["displayName"] = value  # local until save(), as in exchangelib

    @property
    def parent(self):
        if self._default:
            return self.account.root
        return self._parent if self._parent is not None else self.account.tasks

    @property
    def root(self):
        return self.account.root

    @property
    def children(self) -> list[TasksFolder]:
        """The other To Do lists, below the default one (only the default list has children)."""
        if not self._default:
            return []
        return [
            TasksFolder._from_graph(self.account, row, parent=self)
            for row in self._lists()
            if row.get("wellknownListName") != DEFAULT_LIST
        ]

    def __truediv__(self, name: str) -> TasksFolder:
        for child in self.children:
            if child.name == name:
                return child
        raise ErrorFolderNotFound(f"No To Do list named {name!r}")

    @property
    def total_count(self) -> int:
        return self.all().count()

    # --- writing ----------------------------------------------------------------------------------

    def save(self) -> TasksFolder:
        """Create the To Do list (exchangelib: a Tasks folder below account.tasks), or rename it."""
        name = self._data.get("displayName")
        if not name:
            raise ValueError("A To Do list needs a name")
        if self._default:
            raise UnsupportedFeature("The default To Do list cannot be renamed through Graph.")
        if self._list_id is None:
            data = (
                self._send(
                    "POST", f"{self.account.mailbox_path}/todo/lists", json={"displayName": name}, write=True
                ).json
                or {}
            )
            self._list_id, self._data = data.get("id"), dict(data)
        else:
            self._send("PATCH", self._path, json={"displayName": name}, write=True)
        return self

    def delete(self, delete_type: Any = None) -> None:
        """Delete the To Do list with its tasks."""
        if self._default:
            raise UnsupportedFeature("The default To Do list cannot be deleted.")
        self._send("DELETE", self._path, write=True)
        self._list_id = None
        self._data.pop("id", None)

    # --- queries (the exchangelib folder API) ---------------------------------------------------

    def all(self):
        from ..query import QuerySet

        return QuerySet(self)

    def none(self):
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

    def sync_items(
        self,
        sync_state: Any = None,
        only_fields: Any = None,
        ignore: Any = None,
        max_changes_returned: Any = None,
        sync_scope: Any = None,
    ) -> Any:
        """exchangelib's sync_items() on Graph's todo tasks/delta (see ewsgraph._sync)."""
        from .._sync import sync_items

        return sync_items(
            self, sync_state or self.item_sync_state, only_fields, ignore, max_changes_returned, sync_scope
        )

    def sync_hierarchy(self, sync_state: Any = None, only_fields: Any = None) -> Any:
        from .._sync import sync_hierarchy

        return sync_hierarchy(self, sync_state, only_fields)


Tasks = TasksFolder  # exchangelib.folders.Tasks: Tasks(parent=account.tasks, name=...)
