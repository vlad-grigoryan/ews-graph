"""Task: exchangelib's Outlook task on Graph's Microsoft To Do API (permission Tasks.ReadWrite.All).

Checked on the test tenant, 15.11.2026:
- the default To Do list ("Tasks", wellknownListName defaultList) is EWS's Tasks folder, with the same
  id, and a task's id is its EWS id in Graph's base64 alphabet, as for messages (ewsgraph._ids);
- To Do keeps the task's title, text body, importance, categories, status, due, start and completion
  dates, reminder and recurrence, and EWS reads them all back the same; an HTML body comes back as text;
- the other Outlook fields (percent complete, total and actual work, mileage, billing information,
  sensitivity) are MAPI properties Graph reads through $expand on the task but cannot write (PATCH or
  POST with them: 500). ewsgraph reads them; setting one to a value To Do would not keep raises
  UnsupportedFeature before any request. Graph's todoTask has no multiValueExtendedProperties (400), so
  companies and contacts are not read at all. percent_complete follows the status as EWS does for a To
  Do task: 100 when completed, else the stored value, else 0;
- To Do refuses $select, not() and $orderby on the title, and returns no @odata.count
  (folders/tasks.py tells the query compiler);
- DELETE removes the task for good (EWS no longer finds it).
"""

from __future__ import annotations

from copy import deepcopy
from decimal import Decimal

from .._ids import path_id
from ..constants import AUTO_RESOLVE
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, TransportError, UnsupportedFeature, mark_outcome_unknown
from ._permissions import missing_permission

READ = "Tasks.Read.All"
WRITE = "Tasks.ReadWrite.All"

_TASK = "{00062003-0000-0000-C000-000000000046}"  # PSETID_Task
_COMMON = "{00062008-0000-0000-C000-000000000046}"  # PSETID_Common
# exchangelib field -> (Graph extended property id, collection, conversion)
MAPI = {
    "percent_complete": (f"Double {_TASK} Id 0x8102", "singleValueExtendedProperties", "percent"),
    "actual_work": (f"Integer {_TASK} Id 0x8110", "singleValueExtendedProperties", "int"),
    "total_work": (f"Integer {_TASK} Id 0x8111", "singleValueExtendedProperties", "int"),
    "mileage": (f"String {_COMMON} Id 0x8534", "singleValueExtendedProperties", "str"),
    "billing_information": (f"String {_COMMON} Id 0x8535", "singleValueExtendedProperties", "str"),
    "sensitivity": ("Integer 0x36", "singleValueExtendedProperties", "sensitivity"),
}
_SENSITIVITY = {0: "Normal", 1: "Personal", 2: "Private", 3: "Confidential"}


def _key(prop_id: str) -> str:
    """Graph lowercases the GUID and drops leading zeros in the id: compare by meaning."""
    kind, _, rest = prop_id.partition(" ")
    parts = rest.lower().split()
    if parts and parts[-1].startswith("0x"):
        parts[-1] = hex(int(parts[-1], 16))
    return " ".join([kind.lower(), *parts])


def expand_param(names=None) -> str | None:
    """$expand for the MAPI-backed fields among `names` (None: all)."""
    wanted = [name for name in MAPI if names is None or name in names]
    by_collection: dict[str, list[str]] = {}
    for name in wanted:
        prop_id, collection, _ = MAPI[name]
        by_collection.setdefault(collection, []).append(f"id eq '{prop_id}'")
    parts = [f"{collection}($filter={' or '.join(ids)})" for collection, ids in by_collection.items()]
    return ",".join(parts) or None


def _convert(value, conversion):
    if value is None:
        return None
    if conversion == "percent":  # Graph: a fraction as text ("0.5"); EWS: Decimal('50')
        percent = Decimal(str(value)) * 100
        return percent.quantize(Decimal(1)) if percent == percent.to_integral_value() else percent.normalize()
    if conversion == "int":
        return int(value)
    if conversion == "sensitivity":
        return _SENSITIVITY.get(int(value), "Normal")
    if conversion == "strings":
        return list(value) or None
    return value or None


class TaskMixin:
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._snapshot = None
        if self.status is None and "status" not in kwargs:
            self.status = "NotStarted"  # exchangelib's default
        if self.percent_complete is None and "percent_complete" not in kwargs:
            self.percent_complete = Decimal(0)  # exchangelib's default

    @classmethod
    def expand_param(cls, names=None):
        own = expand_param(None if names is None else set(names))
        registered = super().expand_param(names)
        return ",".join(part for part in (own, registered) if part) or None

    @classmethod
    def from_graph(cls, data, **kwargs):
        item = super().from_graph(data, **kwargs)
        values = {}
        for collection in ("singleValueExtendedProperties", "multiValueExtendedProperties"):
            for entry in data.get(collection) or ():
                values[_key(entry.get("id", ""))] = entry.get("value")
        expanded = any(c in data for c in ("singleValueExtendedProperties", "multiValueExtendedProperties"))
        for name, (prop_id, _, conversion) in MAPI.items():
            setattr(item, name, _convert(values.get(_key(prop_id)), conversion))
        if expanded:
            item._loaded = item._loaded | set(MAPI)
        if item.status == "Completed":
            item.percent_complete = Decimal(100)  # EWS: a completed task is 100 %
        elif item.percent_complete is None and expanded:
            item.percent_complete = Decimal(0)
        if item.sensitivity is None and expanded:
            item.sensitivity = "Normal"
        item._remember()
        return item

    def _remember(self):
        self._snapshot = {name: deepcopy(getattr(self, name)) for name in type(self).field_names()}

    def _changed_names(self):
        changed = []
        for name in type(self).field_names():
            value = getattr(self, name)
            if self._snapshot is None:
                if value is not None:
                    changed.append(name)
            elif value != self._snapshot.get(name):
                changed.append(name)
        return changed

    # --- writing ------------------------------------------------------------------------------

    def clean(self, version=None):
        """exchangelib's Task.clean(): a completed task is 100 %, a task not started 0 %."""
        if self.due_date and self.start_date and self.due_date < self.start_date:
            self.due_date = self.start_date
        if self.percent_complete is not None:
            if self.status == "Completed":
                self.percent_complete = Decimal(100)
            elif self.status == "NotStarted":
                self.percent_complete = Decimal(0)

    def _check_writable(self, names):
        """The MAPI-backed fields Graph cannot write: refuse a value To Do would not keep."""
        for name in names:
            if name not in MAPI:
                continue
            value = getattr(self, name)
            old = None if self._snapshot is None else self._snapshot.get(name)
            if name == "percent_complete" and value in (None, Decimal(0), Decimal(100), old):
                continue
            if name == "sensitivity" and value in (None, "Normal", old):
                continue
            if value in (None, old):
                continue
            raise UnsupportedFeature(
                f"Task.{name} cannot be written through Microsoft Graph: To Do keeps it as an Outlook (MAPI) "
                "property, which Graph reads but refuses to write (500, test tenant 15.11.2026).",
                reason="Graph's To Do API cannot write Outlook's task properties",
                replacement="status (Completed sets 100 %)" if name == "percent_complete" else None,
            )

    def save(
        self, update_fields=None, conflict_resolution=AUTO_RESOLVE, send_meeting_invitations="SendToNone"
    ):
        if conflict_resolution != AUTO_RESOLVE:
            raise UnsupportedFeature(
                f"conflict_resolution={conflict_resolution!r} is not supported: Graph always applies the "
                "change (exchangelib's AUTO_RESOLVE).",
                replacement="the default conflict_resolution=AUTO_RESOLVE",
            )
        self._require_account()
        self.clean()
        if self.id:
            self._update(update_fields)
        else:
            if update_fields:
                raise ValueError("'update_fields' is only valid for updates")
            self._create()
        return self

    def _writable(self, names):
        return [name for name in names if name not in MAPI and not self.get_field(name).read_only]

    def _create(self):
        if not self.subject:
            raise ValueError("'subject' is required: To Do needs a title")
        names = [n for n in type(self).field_names() if getattr(self, n) is not None]
        self._check_writable(names)
        body = self.to_graph(self._writable(names))
        folder = self.folder if getattr(self.folder, "tasks_path", None) else self.account.tasks
        note = (
            f"The task may have been created in {folder}; look for it there before saving this object again."
        )
        try:
            response = self._call("POST", folder.tasks_path, json=body)
        except TransportError as exc:
            if exc.outcome_unknown:
                mark_outcome_unknown(exc, note)
            raise
        data = response.json or {}
        if not data.get("id"):
            raise mark_outcome_unknown(
                TransportError("Graph did not return an ID for the created task"), note
            )
        self.folder = folder
        self.id, self.changekey = data["id"], None
        fresh = type(self).from_graph(data, account=self.account, folder=folder)
        for name in (
            "datetime_created",
            "last_modified_time",
            "complete_date",
            "has_attachments",
            "is_complete",
            "status_description",
            "is_recurring",
            "status",
        ):
            setattr(self, name, getattr(fresh, name))
        self._remember()

    def _update(self, update_fields):
        names = list(update_fields) if update_fields else self._changed_names()
        for name in names:
            if name not in MAPI and self.get_field(name).read_only and update_fields:
                raise ValueError(f"{name} is read-only")
        self._check_writable(names)
        names = self._writable(names)
        if not names:
            return
        body = self.to_graph(names)
        for name in names:  # To Do ignores null for a list: [] clears it
            field = self.get_field(name)
            if field.kind == "strings" and body.get(field.graph_property) is None:
                body[field.graph_property] = []
            elif field.kind == "task_body" and body.get(field.graph_property) is None:
                body[field.graph_property] = {"contentType": "text", "content": ""}
        data = self._call("PATCH", self._task_path(), json=body).json or {}
        fresh = type(self).from_graph(data, account=self.account, folder=self.folder) if data else None
        if fresh is not None:
            for name in (
                "last_modified_time",
                "complete_date",
                "is_complete",
                "status_description",
                "is_recurring",
            ):
                setattr(self, name, getattr(fresh, name))
        self._remember()

    def complete(self):
        """exchangelib's Task.complete(): mark the task completed and save it."""
        self.status = "Completed"
        self.percent_complete = Decimal(100)
        self.save()

    def refresh(self):
        """Reload every field from the server (exchangelib's Item.refresh()). Returns self."""
        self._require_id("refresh()")
        params = {}
        expand = type(self).expand_param()
        if expand:
            params["$expand"] = expand
        data = self._call("GET", self._task_path(), params=params, permission=READ).json or {}
        fresh = type(self).from_graph(data, account=self.account, folder=self.folder)
        for name in type(self).field_names():
            setattr(self, name, getattr(fresh, name))
        self._loaded, self._snapshot = fresh._loaded, fresh._snapshot
        return self

    # --- deleting -----------------------------------------------------------------------------

    def delete(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences="AllOccurrences",
        suppress_read_receipts=True,
    ):
        """Graph's DELETE: the task is gone for good, as exchangelib's delete() (hard delete)."""
        self._require_id("delete()")
        self._call("DELETE", self._task_path())
        self.id = self.changekey = None
        self.folder = None

    def _refused(self, operation, replacement):
        raise UnsupportedFeature(
            f"Task.{operation}() is not supported: Microsoft Graph's To Do API has no {operation} for tasks.",
            reason=f"Graph has no {operation} action for To Do tasks",
            replacement=replacement,
        )

    def move_to_trash(self, *args, **kwargs):
        self._refused("move_to_trash", "delete()")

    def soft_delete(self, *args, **kwargs):
        self._refused("soft_delete", "delete()")

    def move(self, to_folder):
        self._refused("move", "create the task in the other list and delete this one")

    def copy(self, to_folder):
        self._refused("copy", "create a new Task with the same fields in the other list")

    # --- helpers ------------------------------------------------------------------------------

    def _require_account(self):
        if not self.account:
            raise ValueError("Task must have an account")

    def _require_id(self, operation):
        self._require_account()
        if not self.id:
            raise ValueError(f"Task.{operation} needs an item ID (save() it first)")

    def _task_path(self):
        folder = self.folder if getattr(self.folder, "tasks_path", None) else self.account.tasks
        return f"{folder.tasks_path}/{path_id(self.id)}"

    def _call(self, method, path, *, params=None, json=None, permission=WRITE):
        try:
            return self.account.transport.send(
                GraphRequest(
                    method, path, params=params or {}, json=json, mailbox=self.account.primary_smtp_address
                )
            )
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, permission, self.account) from exc
