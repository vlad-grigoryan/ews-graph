"""Extensible item models backed by the shared Graph field maps."""

from __future__ import annotations

from functools import cache

from .. import _ids
from ..constants import (  # exchangelib.items names: `from ewsgraph.items import SEND_TO_NONE` works
    ALL_OCCURRENCES,
    ALWAYS_OVERWRITE,
    ASSOCIATED,
    AUTO_RESOLVE,
    HARD_DELETE,
    MOVE_TO_DELETED_ITEMS,
    NEVER_OVERWRITE,
    SAVE_ONLY,
    SEND_AND_SAVE_COPY,
    SEND_MEETING_CANCELLATIONS_CHOICES,
    SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES,
    SEND_MEETING_INVITATIONS_CHOICES,
    SEND_ONLY,
    SEND_ONLY_TO_ALL,
    SEND_ONLY_TO_CHANGED,
    SEND_TO_ALL_AND_SAVE_COPY,
    SEND_TO_CHANGED_AND_SAVE_COPY,
    SEND_TO_NONE,
    SHALLOW,
    SOFT_DELETE,
    SPECIFIED_OCCURRENCE_ONLY,
)
from ..errors import InvalidField, UnsupportedField
from ..fields import SimpleField
from ..spec_data import load_json
from . import _extended
from ._actions import ActionsMixin
from ._attachments import AttachmentsMixin
from ._calendar import CalendarItemMixin
from ._contact import ContactMixin
from ._meeting import MeetingRequestMixin, meeting_class
from ._mime import MimeContentMixin
from ._on_access import MessageOnAccessMixin, TextBodyMixin, fill_from_row
from ._responses import AcceptItem, CancelCalendarItem, DeclineItem, TentativelyAcceptItem
from ._send import SendMixin
from ._task import TaskMixin

CHANGE_KEY = "changeKey"  # selected on every item read: see _Item.default_select


@cache
def _spec(filename):
    data = load_json(f"fields/{filename}.json")
    fields = {
        row["name"]: SimpleField(
            row["name"],
            row["graph"],
            row.get("filter_path"),
            row.get("sortable", False),
            row.get("read_only", False),
            row["type"],
            row.get("order_floor"),
        )
        for row in data["fields"]
    }
    unsupported = {row["name"]: row for row in data.get("unsupported", [])}
    return fields, unsupported


class _Item:
    _SPEC = ""

    def __init__(self, account=None, folder=None, **kwargs):
        folder_account = getattr(folder, "account", None)
        if folder_account is not None:  # exchangelib: a folder with an account gives the item its account
            if account is not None and account is not folder_account and account != folder_account:
                raise ValueError("'account' does not match 'folder.account'")
            account = folder_account
        self.account, self.folder = account, folder
        self.id = kwargs.pop("id", None)
        self.changekey = kwargs.pop("changekey", None)
        # fields Graph returned, so None there means empty (as in exchangelib), not "not loaded"
        self._loaded = frozenset()
        fields, _ = _spec(self._SPEC)
        for name in (*fields, *_extended.registered(type(self))):
            setattr(self, name, None)
        for name, value in kwargs.items():
            self.get_field(name)
            setattr(self, name, value)

    # ids and changekeys in exchangelib's (EWS's) form, whatever form they come in (ewsgraph._ids)
    @property
    def id(self):
        return self.__dict__.get("_id")

    @id.setter
    def id(self, value):
        self.__dict__["_id"] = _ids.to_ews(value)

    @property
    def changekey(self):
        return self.__dict__.get("_changekey")

    @changekey.setter
    def changekey(self, value):
        self.__dict__["_changekey"] = self._ews_changekey(value)

    @staticmethod
    def _ews_changekey(value):
        return _ids.to_ews(value)

    def __getattr__(self, name):
        if not name.startswith("_") and name in _extended.registered(type(self)):
            return None  # registered after this item was made
        if name in _spec(self._SPEC)[1]:
            self.get_field(name)
        raise AttributeError(name)

    @classmethod
    def get_field(cls, name):
        fields, unsupported = _spec(cls._SPEC)
        if name in fields:
            return fields[name]
        extended = _extended.fields(cls)
        if name in extended:
            return extended[name]
        if name in unsupported:
            row = unsupported[name]
            raise UnsupportedField(
                cls.MODEL_NAME, name, reason=row["reason"], replacement=row.get("replacement"),
                graph_property=row.get("graph"),
            )
        raise InvalidField(f"Unknown field {name!r} on {cls.MODEL_NAME}")

    @classmethod
    def register(cls, attr_name, attr_cls):
        """exchangelib's Item.register(): an ExtendedProperty subclass as a field (see _extended.py)."""
        _extended.register(cls, attr_name, attr_cls)

    @classmethod
    def deregister(cls, attr_name):
        _extended.deregister(cls, attr_name)

    @classmethod
    def field_names(cls):
        """The spec's fields and the registered extended properties."""
        return [*_spec(cls._SPEC)[0], *_extended.registered(cls)]

    @classmethod
    def read_params(cls):
        """$select (and $expand for registered extended properties) to read the whole item."""
        params = {"$select": ",".join(cls.default_select())}
        expand = cls.expand_param()
        if expand:
            params["$expand"] = expand
        return params

    @classmethod
    def expand_param(cls, names=None):
        """$expand for the registered extended properties among `names` (None: all), or None."""
        return _extended.expand_param(cls, names)

    @classmethod
    def default_select(cls):
        """Every field's Graph property, and changeKey: Graph sends it only when selected, and an
        exchangelib item always carries its changekey (its ItemId has one)."""
        props = (prop for field in _spec(cls._SPEC)[0].values() for prop in field.graph_properties)
        return (*dict.fromkeys(props), CHANGE_KEY)

    @classmethod
    def from_graph(cls, data, *, account=None, folder=None):
        obj = cls(account=account, folder=folder, id=data.get("id"), changekey=data.get("changeKey"))
        fields = _spec(cls._SPEC)[0].values()
        for field in fields:
            setattr(obj, field.name, field.from_graph(data))
        loaded = {field.name for field in fields if field.graph_property in data}
        for field in _extended.fields(cls).values():
            setattr(obj, field.name, field.from_graph(data))
            if field.graph_property in data:
                loaded.add(field.name)
        obj._loaded = frozenset(loaded)
        fill_from_row(obj, data)  # only("headers"): internetMessageHeaders came with the row
        return obj

    def to_graph(self, fields=None):
        available = _spec(self._SPEC)[0]
        explicit = fields is not None
        names = list(fields) if explicit else [*available, *_extended.registered(type(self))]
        attendee_names = ("required_attendees", "optional_attendees", "resources")  # one Graph list
        if self.id and any(name in names and (explicit or getattr(self, name, None) is not None)
                           for name in attendee_names):
            for name in attendee_names:
                if getattr(self, name, None) is None and name not in self._loaded:
                    raise ValueError(
                        f"Cannot update attendees: {name} is not loaded; "
                        "Graph replaces the entire attendees list"
                    )
                if name not in names:
                    names.append(name)
        result = {}
        for name in names:
            field = self.get_field(name)
            if field.read_only:
                if explicit:
                    raise ValueError(f"{name} is read-only")
                continue
            value = getattr(self, name)
            if value is None and not explicit:
                continue
            fragment = field.to_graph(value)
            if field.kind == "extended":  # one Graph list for every extended property
                for key, entries in fragment.items():
                    result.setdefault(key, []).extend(entries)
            elif field.kind.endswith("_attendees") and self.id:
                # one Graph list for both kinds; a loaded kind that is None adds no one
                result.setdefault(field.graph_property, []).extend(fragment[field.graph_property] or [])
            elif field.kind.endswith("_attendees") and field.graph_property in result:
                result[field.graph_property].extend(fragment[field.graph_property] or [])
            else:
                result.update(fragment)
        return result


class Message(
    SendMixin, ActionsMixin, AttachmentsMixin, MimeContentMixin, MessageOnAccessMixin, TextBodyMixin, _Item
):
    MODEL_NAME = "Message"
    _SPEC = "message"

    @classmethod
    def from_graph(cls, data, **kwargs):
        if cls is Message:
            meeting = meeting_class(data)
            if meeting is not None:  # Graph lists meeting messages with the others
                return meeting.from_graph(data, **kwargs)
        return super().from_graph(data, **kwargs)


class CalendarItem(CalendarItemMixin, AttachmentsMixin, TextBodyMixin, _Item):
    MODEL_NAME = "CalendarItem"
    _SPEC = "calendar_item"
    _ATTACHMENT_PARENT = "events"  # /events/{id}/attachments; Calendars.* permissions (attachments._api)
    _ews_changekey = staticmethod(_ids.event_changekey_to_ews)  # Graph drops EWS's 8-byte head


class Contact(ContactMixin, _Item):
    MODEL_NAME = "Contact"
    _SPEC = "contact"


class Task(TaskMixin, _Item):
    """exchangelib's Task on Microsoft To Do (account.tasks): see _task.py."""

    MODEL_NAME = "Task"
    _SPEC = "task"
    NOT_STARTED = "NotStarted"
    COMPLETED = "Completed"


# exchangelib's meeting messages: the message fields and item operations, but not Message subclasses
# (as in exchangelib, isinstance(meeting_request, Message) is False). See _meeting.py.
class _MeetingItem(SendMixin, ActionsMixin, AttachmentsMixin, MimeContentMixin, MessageOnAccessMixin,
                   TextBodyMixin, _Item):
    _SPEC = "message"


class MeetingRequest(MeetingRequestMixin, _MeetingItem):
    MODEL_NAME = "MeetingRequest"


class MeetingResponse(_MeetingItem):
    MODEL_NAME = "MeetingResponse"


class MeetingCancellation(_MeetingItem):
    MODEL_NAME = "MeetingCancellation"


class MeetingMessage(_MeetingItem):
    MODEL_NAME = "MeetingMessage"


class _AnyItem(type):
    def __instancecheck__(cls, obj):
        return isinstance(obj, _Item)

    def __subclasscheck__(cls, sub):
        return isinstance(sub, type) and issubclass(sub, _Item)


class Item(metaclass=_AnyItem):
    """exchangelib's base class of items, for isinstance() and type hints: every ewsgraph item is an
    Item. A generic Item is not created; create a Message, CalendarItem or Contact."""

    def __init__(self, *args, **kwargs):
        from .._planned import NEVER, refusal

        raise refusal("Item()", NEVER, "Graph keeps messages, events and contacts in separate resources.",
                      "Message(...), CalendarItem(...) or Contact(...)")

    @classmethod
    def register(cls, attr_name, attr_cls):
        return _Item.register(attr_name, attr_cls)

    @classmethod
    def deregister(cls, attr_name):
        return _Item.deregister(attr_name)


# exchangelib.items CalendarItem.type values
SINGLE = "Single"
OCCURRENCE = "Occurrence"
EXCEPTION = "Exception"
RECURRING_MASTER = "RecurringMaster"
CALENDAR_ITEM_CHOICES = (SINGLE, OCCURRENCE, EXCEPTION, RECURRING_MASTER)

# the other exchangelib.items names, same values
ID_ONLY, DEFAULT, ALL_PROPERTIES = "IdOnly", "Default", "AllProperties"
SHAPE_CHOICES = (ID_ONLY, DEFAULT, ALL_PROPERTIES)
SOFT_DELETED = "SoftDeleted"
ITEM_TRAVERSAL_CHOICES = (SHALLOW, SOFT_DELETED, ASSOCIATED)
DELETE_TYPE_CHOICES = (HARD_DELETE, SOFT_DELETE, MOVE_TO_DELETED_ITEMS)
CONFLICT_RESOLUTION_CHOICES = (NEVER_OVERWRITE, AUTO_RESOLVE, ALWAYS_OVERWRITE)
MESSAGE_DISPOSITION_CHOICES = (SAVE_ONLY, SEND_ONLY, SEND_AND_SAVE_COPY)
AFFECTED_TASK_OCCURRENCES_CHOICES = (ALL_OCCURRENCES, SPECIFIED_OCCURRENCE_ONLY)
ACTIVE_DIRECTORY, ACTIVE_DIRECTORY_CONTACTS = "ActiveDirectory", "ActiveDirectoryContacts"
CONTACTS, CONTACTS_ACTIVE_DIRECTORY = "Contacts", "ContactsActiveDirectory"
SEARCH_SCOPE_CHOICES = (ACTIVE_DIRECTORY, ACTIVE_DIRECTORY_CONTACTS, CONTACTS, CONTACTS_ACTIVE_DIRECTORY)
CONFERENCE_TYPES = ("NetMeeting", "NetShow", "Chat")

from .._planned import DistributionList, Persona, PostItem, PostReplyItem  # noqa: E402
from ._actions import ForwardItem, ReplyAllToItem, ReplyToItem  # noqa: E402

MESSAGE_ITEM_CLASSES = (Message, MeetingRequest, MeetingResponse, MeetingCancellation)
CONTACT_ITEM_CLASSES = (Contact, DistributionList)
TASK_ITEM_CLASSES = (Task,)
ITEM_CLASSES = (CalendarItem, Contact, DistributionList, Item, Message, MeetingMessage, MeetingRequest,
                MeetingResponse, MeetingCancellation, PostItem, Task)


__all__ = [
    "AcceptItem",
    "CALENDAR_ITEM_CHOICES",
    "CalendarItem",
    "CancelCalendarItem",
    "Contact",
    "DeclineItem",
    "EXCEPTION",
    "MeetingCancellation",
    "MeetingMessage",
    "MeetingRequest",
    "MeetingResponse",
    "Message",
    "OCCURRENCE",
    "RECURRING_MASTER",
    "SINGLE",
    "TentativelyAcceptItem",
    "ALL_OCCURRENCES",
    "ALWAYS_OVERWRITE",
    "AUTO_RESOLVE",
    "HARD_DELETE",
    "MOVE_TO_DELETED_ITEMS",
    "NEVER_OVERWRITE",
    "SAVE_ONLY",
    "SEND_AND_SAVE_COPY",
    "SEND_MEETING_CANCELLATIONS_CHOICES",
    "SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES",
    "SEND_MEETING_INVITATIONS_CHOICES",
    "SEND_ONLY",
    "SEND_ONLY_TO_ALL",
    "SEND_ONLY_TO_CHANGED",
    "SEND_TO_ALL_AND_SAVE_COPY",
    "SEND_TO_CHANGED_AND_SAVE_COPY",
    "SEND_TO_NONE",
    "SOFT_DELETE",
    "SPECIFIED_OCCURRENCE_ONLY",
    "ACTIVE_DIRECTORY",
    "ACTIVE_DIRECTORY_CONTACTS",
    "AFFECTED_TASK_OCCURRENCES_CHOICES",
    "ALL_PROPERTIES",
    "ASSOCIATED",
    "CONFERENCE_TYPES",
    "CONFLICT_RESOLUTION_CHOICES",
    "CONTACTS",
    "CONTACTS_ACTIVE_DIRECTORY",
    "CONTACT_ITEM_CLASSES",
    "DEFAULT",
    "DELETE_TYPE_CHOICES",
    "DistributionList",
    "ForwardItem",
    "ID_ONLY",
    "ITEM_CLASSES",
    "ITEM_TRAVERSAL_CHOICES",
    "Item",
    "MESSAGE_DISPOSITION_CHOICES",
    "MESSAGE_ITEM_CLASSES",
    "Persona",
    "PostItem",
    "PostReplyItem",
    "ReplyAllToItem",
    "ReplyToItem",
    "SEARCH_SCOPE_CHOICES",
    "SHALLOW",
    "SHAPE_CHOICES",
    "SOFT_DELETED",
    "TASK_ITEM_CLASSES",
    "Task",
]
