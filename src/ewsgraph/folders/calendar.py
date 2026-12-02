"""account.calendar: the mailbox's default calendar, and calendar.view(start, end).

Graph behaviour these rely on (checked on a tenant, 11.11.2026):
- /calendar/events returns single events and series masters, like exchangelib's filter();
  /calendar/calendarView expands recurring series into occurrences, like exchangelib's view();
- $filter on start/dateTime and end/dateTime compares times in UTC, exact bounds included;
- $orderby works on events without a matching $filter (the InefficientFilter rule is for messages);
- calendarView takes $filter, $orderby, $top, $skip and $count as well;
- start and end come back in UTC, as exchangelib's do.

exchangelib's view() takes no filter() (EWS refuses restrictions on a calendar view). Graph accepts
them, so ewsgraph lets them through.

Other calendars. Graph lists a mailbox's calendars flat at /users/{id}/calendars. A calendar made
in Outlook or through Graph (POST /calendars) is a child folder of the default calendar, so EWS and
exchangelib find it as ``account.calendar / "Name"`` and in ``account.calendar.children`` (checked
on a tenant 11.11.2026), and ewsgraph does the same:
- ``account.calendar.children``: the mailbox's own calendars other than the default one;
- ``account.calendar / "Name"`` (case-insensitive, as in exchangelib) and ``//``;
- ``Calendar(parent=account.calendar, name="Name").save()`` creates one, ``.save()`` after a name
  change renames it, ``.delete()`` deletes it with its events.
Not reachable: a calendar folder created through EWS (exchangelib's Calendar(...).save()) has no
entry in Outlook's calendar list, and Graph does not return it at all (checked 11.11.2026).
Graph has no nested calendars, so a calendar's own ``children`` is empty and only the default
calendar can be a parent.
"""

from __future__ import annotations

import datetime as dt
from collections.abc import Mapping
from typing import Any
from urllib.parse import quote

from ..constants import HARD_DELETE, MOVE_TO_DELETED_ITEMS, SOFT_DELETE
from ..contracts import GraphRequest
from ..errors import ErrorFolderNotFound, MultipleObjectsReturned, UnsupportedFeature

__all__ = ["Calendar", "CalendarFolder", "CalendarView"]

CALENDAR_SELECT = "id,name,isDefaultCalendar,owner"


def _view_bound(name: str, value: Any) -> str:
    if not isinstance(value, dt.datetime) or value.utcoffset() is None:
        raise ValueError(f"view() needs a timezone-aware datetime for {name!r}, not {value!r}")
    return value.astimezone(dt.timezone.utc).isoformat().replace("+00:00", "Z")


class _CalendarSource:
    """What a QuerySet over calendar items needs (ewsgraph.contracts.QuerySource)."""

    orderby_needs_filter = False
    # Graph's /events (test tenant 12.11.2026): not(...) and contains(body/content, ...) fail with 500,
    # categories/any() with 400; ne, contains/startswith on subject and categories/any(c:c eq ...) work.
    odata_not = False
    odata_body = False
    odata_list_exists = False
    odata_search = False  # $search on /events: 501 SearchEvents ("not currently supported")

    def __init__(self, account: Any):
        self.account = account

    def sync_items(self, sync_state: Any = None, only_fields: Any = None, ignore: Any = None,
                   max_changes_returned: Any = None, sync_scope: Any = None) -> Any:
        """Refused: Graph v1.0 has no delta query for a calendar's items (see ewsgraph._sync)."""
        from .._sync import _target

        _target(self)

    def sync_hierarchy(self, sync_state: Any = None, only_fields: Any = None) -> Any:
        from .._sync import sync_hierarchy

        return sync_hierarchy(self, sync_state, only_fields)

    @property
    def transport(self):
        return self.account.transport

    @property
    def mailbox(self) -> str:
        return self.account.primary_smtp_address

    @property
    def item_model(self):
        from ..items import CalendarItem

        return CalendarItem

    @property
    def base_params(self) -> Mapping[str, str]:
        return {}

    @property
    def _calendar_path(self) -> str:
        return f"{self.account.mailbox_path}/calendar"

    @property
    def events_path(self) -> str:
        """Where new events of this calendar are created."""
        return f"{self._calendar_path}/events"


class CalendarFolder(_CalendarSource):
    """exchangelib's Calendar folder: ``account.calendar`` (the default calendar), one of its child
    calendars, or ``Calendar(parent=account.calendar, name=...)`` before save(). Items are
    CalendarItem; the folder's own data takes one GET."""

    folder_class = "IPF.Appointment"
    DISTINGUISHED_FOLDER_ID = "calendar"

    def __init__(
        self,
        account: Any = None,
        calendar_id: str | None = None,
        *,
        parent: Any = None,
        name: str | None = None,
        **kwargs: Any,
    ):
        exchangelib_id = kwargs.pop("id", None)
        kwargs.pop("changekey", None)
        kwargs.pop("root", None)
        if kwargs:
            raise TypeError(f"Calendar() got unexpected keyword arguments: {', '.join(sorted(kwargs))}")
        if account is None:
            account = getattr(parent, "account", None)
        if account is None:
            raise ValueError("Calendar needs an account: Calendar(parent=account.calendar, name=...)")
        super().__init__(account)
        self._calendar_id = calendar_id or exchangelib_id
        self._parent = parent
        self._default = calendar_id is None and exchangelib_id is None and parent is None and name is None
        self._data: dict[str, Any] = {}
        self._saved_name: str | None = None
        if name is not None:
            self._data["name"] = name

    @classmethod
    def _from_graph(cls, account: Any, data: Mapping[str, Any], parent: Any) -> CalendarFolder:
        folder = cls(account, data["id"], parent=parent)
        folder._data = dict(data)
        folder._saved_name = data.get("name")
        return folder

    def __repr__(self) -> str:
        if self._default:
            return "CalendarFolder('calendar')"
        name = self._data.get("name")
        return f"CalendarFolder(id={self._calendar_id!r}, name={name!r})"

    def __str__(self) -> str:
        return f"Calendar ({self._data.get('name') or ('calendar' if self._default else self._calendar_id)})"

    def __eq__(self, other: Any) -> bool:
        if not isinstance(other, CalendarFolder) or other.account is not self.account:
            return NotImplemented
        if self._default or other._default:
            return self._default == other._default or self.id == other.id
        return self._calendar_id is not None and self._calendar_id == other._calendar_id

    __hash__ = object.__hash__

    @property
    def _calendar_path(self) -> str:
        if self._default:
            return f"{self.account.mailbox_path}/calendar"
        if self._calendar_id is None:
            raise ValueError("This Calendar has no id because it was never saved: save() it first")
        return f"{self.account.mailbox_path}/calendars/{quote(self._calendar_id, safe='')}"

    @property
    def collection_path(self) -> str:
        return self.events_path

    # --- folder data --------------------------------------------------------------------------------

    def _load(self) -> None:
        if not self._data.get("id") and (self._default or self._calendar_id):
            self.refresh()

    def refresh(self) -> CalendarFolder:
        params = {"$select": CALENDAR_SELECT}
        request = GraphRequest("GET", self._calendar_path, params=params, mailbox=self.mailbox)
        self._data = dict(self.transport.send(request).json or {})
        self._saved_name = self._data.get("name")
        return self

    @property
    def id(self) -> str | None:
        if self._calendar_id is not None:
            return self._calendar_id
        if not self._default:
            return None
        self._load()
        return self._data.get("id")

    @property
    def changekey(self) -> None:
        return None

    @property
    def name(self) -> str | None:
        if "name" not in self._data:
            self._load()
        return self._data.get("name")

    @name.setter
    def name(self, value: str) -> None:
        self._data["name"] = value  # local until save(), as in exchangelib

    @property
    def parent(self):
        """The default calendar's parent is account.root (Top of Information Store), as in EWS; another
        calendar's parent is the default calendar."""
        if self._default:
            return self.account.root
        return self._parent if self._parent is not None else self.account.calendar

    @property
    def root(self):
        return self.account.root

    @property
    def children(self):
        """The mailbox's own calendars other than the default one (Graph has no nested calendars)."""
        from . import FolderCollection

        if not self._default:
            return FolderCollection(self.account, [])
        return FolderCollection(self.account, self._calendars())

    def _calendars(self, name: str | None = None) -> list[CalendarFolder]:
        params = {"$select": CALENDAR_SELECT, "$top": "100"}
        path = f"{self.account.mailbox_path}/calendars"
        request = GraphRequest("GET", path, params=params, mailbox=self.mailbox)
        mailbox = self.mailbox.casefold()
        found = []
        for row in self.transport.paginate(request):
            owner = ((row.get("owner") or {}).get("address") or "").casefold()
            if row.get("isDefaultCalendar") or (owner and owner != mailbox):
                continue  # the default calendar itself, or a calendar shared from another mailbox
            if name is not None and (row.get("name") or "").casefold() != name.casefold():
                continue
            found.append(CalendarFolder._from_graph(self.account, row, parent=self))
        return found

    def _lookup(self, name: Any) -> list[Any]:
        if name == "..":
            return [self.parent]
        if name == ".":
            return [self]
        if not isinstance(name, str):
            raise TypeError(f"a folder name must be a str, not {type(name).__name__}")
        return self._calendars(name) if self._default else []

    def __truediv__(self, other: str):
        matches = self._lookup(other)
        if not matches:
            raise ErrorFolderNotFound(f"No subfolder with name {other!r} in {self}", status=404)
        return matches[0]

    def __floordiv__(self, other: str):
        matches = self._lookup(other)
        if not matches:
            raise ErrorFolderNotFound(f"No subfolder with name {other!r} in {self}", status=404)
        if len(matches) > 1:
            raise MultipleObjectsReturned(f"Expected result length 1, but got {matches}")
        return matches[0]

    # --- create, rename, delete ---------------------------------------------------------------------

    def save(self, update_fields: Any = None) -> CalendarFolder:
        name = self._data.get("name")
        if self._default:
            raise UnsupportedFeature(
                "Renaming the default calendar is not supported: Graph does not allow it.",
                reason="Graph refuses changes to the default calendar's name.",
            )
        if not name:
            raise ValueError("A Calendar needs a name to be saved")
        if self._calendar_id is None:
            parent = self._parent
            if parent is not None and not (isinstance(parent, CalendarFolder) and parent._default):
                raise UnsupportedFeature(
                    "Creating a calendar under another calendar is not supported: Graph creates every "
                    "calendar under the default calendar.",
                    reason="Graph has no nested calendars (POST /calendars).",
                    replacement="Calendar(parent=account.calendar, name=...)",
                )
            request = GraphRequest(
                "POST", f"{self.account.mailbox_path}/calendars", json={"name": name}, mailbox=self.mailbox
            )
            data = self.transport.send(request).json or {}
            self._calendar_id = data.get("id")
            self._data = dict(data)
        elif name != self._saved_name:
            request = GraphRequest("PATCH", self._calendar_path, json={"name": name}, mailbox=self.mailbox)
            self._data.update(self.transport.send(request).json or {})
        self._saved_name = self._data.get("name")
        return self

    def delete(self, delete_type: str = HARD_DELETE) -> None:
        """Delete the calendar and its events. HARD_DELETE (exchangelib's default): gone for good
        (POST /calendars/{id}/permanentDelete). MOVE_TO_DELETED_ITEMS: Graph's DELETE, which moves the
        calendar under Deleted Items (checked on the test tenant 12.11.2026; Graph then no longer lists
        it). The default calendar cannot be deleted, in Graph as in EWS."""
        if self._default:
            raise UnsupportedFeature(
                "Deleting the default calendar is not supported: Exchange does not allow it.",
                reason="The default calendar is a distinguished folder.",
            )
        if self._calendar_id is None:
            raise ValueError("This Calendar was never saved")
        if delete_type == HARD_DELETE:
            request = GraphRequest("POST", f"{self._calendar_path}/permanentDelete", mailbox=self.mailbox)
        elif delete_type == MOVE_TO_DELETED_ITEMS:
            request = GraphRequest("DELETE", self._calendar_path, mailbox=self.mailbox)
        elif delete_type == SOFT_DELETE:
            raise UnsupportedFeature(
                "Calendar.delete(delete_type=SOFT_DELETE) is not supported: Graph cannot put a calendar in "
                "Recoverable Items.",
                reason="Graph deletes a calendar for good (permanentDelete) or moves it to Deleted Items "
                "(DELETE).",
                replacement="delete() (HARD_DELETE) or delete(delete_type=MOVE_TO_DELETED_ITEMS)",
            )
        else:
            raise ValueError(
                f"delete_type must be HARD_DELETE, SOFT_DELETE or MOVE_TO_DELETED_ITEMS, not {delete_type!r}"
            )
        self.transport.send(request)
        self._calendar_id = None
        self._data.pop("id", None)

    @property
    def total_count(self) -> int:
        return self.all().count()

    @property
    def unread_count(self) -> None:
        return None  # EWS returns no unread count for calendar folders (checked 11.11.2026)

    @property
    def child_folder_count(self) -> int:
        return len(self.children)

    # --- queries (the exchangelib folder API) -------------------------------------------------------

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

    def view(self, start: dt.datetime, end: dt.datetime, max_items: int | None = None):
        """Every item and every occurrence of a recurring series that overlaps [start, end]."""
        from ..query import QuerySet

        qs = QuerySet(CalendarView(self, start, end))
        if max_items is not None:
            if not isinstance(max_items, int) or max_items < 1:
                raise ValueError(f"max_items must be a positive integer, not {max_items!r}")
            qs = qs[:max_items]
        return qs


Calendar = CalendarFolder  # exchangelib.folders.Calendar


class CalendarView(_CalendarSource):
    """/calendar/calendarView between two times. Items created from it belong to its calendar."""

    def __init__(self, calendar: CalendarFolder, start: dt.datetime, end: dt.datetime):
        super().__init__(calendar.account)
        self.calendar = calendar
        self.start, self.end = start, end
        self._params = {"startDateTime": _view_bound("start", start), "endDateTime": _view_bound("end", end)}
        if end < start:
            raise ValueError("view() needs 'start' before 'end'")

    def __repr__(self) -> str:
        return f"CalendarView({self._params['startDateTime']}, {self._params['endDateTime']})"

    @property
    def _calendar_path(self) -> str:
        return self.calendar._calendar_path

    @property
    def collection_path(self) -> str:
        return f"{self._calendar_path}/calendarView"

    @property
    def base_params(self) -> Mapping[str, str]:
        return dict(self._params)
