"""In-memory stand-ins for an exchangelib and an ewsgraph Account (read API only). No network.

Both fakes speak the exchangelib query API the runner uses. The "exchangelib" flavour behaves like
exchangelib 5.6 where it matters to the comparison: slicing returns an iterator (not a QuerySet),
datetimes come in a non-UTC zone with microseconds, Mailbox is its own class with upper-case
addresses, unfetched is_read reads False (exchangelib's default) and folders carry folder_class.
Every attribute outside the read API is recorded in `account.violations` and raises AttributeError.
"""

from __future__ import annotations

import datetime as dt
from fnmatch import fnmatch
from itertools import islice
from zoneinfo import ZoneInfo

from ewsgraph import EWSDateTime, Mailbox
from ewsgraph.errors import UnsupportedField
from ewsgraph.fields import UTC as EG_UTC

UTC = dt.timezone.utc
BERLIN = ZoneInfo("Europe/Berlin")
FIELDS = (
    "message_id",
    "subject",
    "sender",
    "author",
    "is_read",
    "datetime_received",
    "datetime_sent",
    "has_attachments",
)


class ELMailbox:
    """exchangelib.Mailbox look-alike: not a dataclass, not ewsgraph's class."""

    def __init__(self, email_address=None, name=None):
        self.email_address = email_address
        self.name = name


class FakeMessage:
    def __init__(self, **fields):
        self.__dict__.update(fields)


def dataset():
    """Canonical messages (UTC, plain addresses), newest first."""
    base = dt.datetime(2026, 11, 9, 12, 0, 0, tzinfo=UTC)
    rows = []
    for i in range(6):
        received = base - dt.timedelta(hours=i)
        rows.append(
            {
                "message_id": f"<m{i}@example.com>",
                "subject": f"Subject {i}",
                "sender": "boss@example.com" if i % 2 == 0 else "other@example.com",
                "author": "boss@example.com" if i % 2 == 0 else "other@example.com",
                "is_read": i % 3 == 0,
                "datetime_received": received,
                "datetime_sent": received - dt.timedelta(minutes=1),
                "has_attachments": i == 1,
            }
        )
    return rows


def events():
    """Canonical calendar items (UTC; all-day items as dates with an inclusive end), by start."""
    return [
        {
            "subject": "Standup",
            "start": dt.datetime(2026, 11, 10, 9, tzinfo=UTC),
            "end": dt.datetime(2026, 11, 10, 9, 15, tzinfo=UTC),
            "is_all_day": False,
            "location": "Room 1",
            "categories": ["Blue category"],
            "organizer": "boss@example.com",
        },
        {
            "subject": "Day off",
            "start": dt.date(2026, 11, 11),
            "end": dt.date(2026, 11, 12),
            "is_all_day": True,
            "location": None,
            "categories": None,
            "organizer": "boss@example.com",
        },
        {
            "subject": "Old",
            "start": dt.datetime(2026, 1, 5, 9, tzinfo=UTC),
            "end": dt.datetime(2026, 1, 5, 10, tzinfo=UTC),
            "is_all_day": False,
            "location": None,
            "categories": None,
            "organizer": "boss@example.com",
        },
    ]


def exchangelib_event(row):
    fields = dict(row)
    for name in ("start", "end"):
        if isinstance(row[name], dt.datetime):
            fields[name] = row[name].astimezone(BERLIN)
    fields["organizer"] = ELMailbox(row["organizer"].upper())
    return FakeMessage(**fields)


def ewsgraph_event(row):
    fields = dict(row)
    fields["organizer"] = Mailbox(email_address=row["organizer"])
    return FakeMessage(**fields)


def _instant(value):
    """A date (all-day start/end) as midnight UTC, so dates and datetimes sort and compare together."""
    if isinstance(value, dt.datetime):
        return value
    return dt.datetime(value.year, value.month, value.day, tzinfo=UTC)


def exchangelib_message(row):
    fields = dict(row)
    for name in ("datetime_received", "datetime_sent"):
        fields[name] = row[name].astimezone(BERLIN).replace(microsecond=654321)  # truncated, not rounded
    for name in ("sender", "author"):
        fields[name] = ELMailbox(row[name].upper(), name="Display Name")
    return FakeMessage(**fields)


def ewsgraph_message(row):
    fields = dict(row)
    for name in ("datetime_received", "datetime_sent"):
        fields[name] = EWSDateTime.from_datetime(row[name].astimezone(EG_UTC))
    for name in ("sender", "author"):
        fields[name] = Mailbox(name="Display Name", email_address=row[name])
    return FakeMessage(**fields)


class FakeFolder:
    def __init__(
        self,
        account,
        name,
        *,
        folder_class="IPF.Note",
        messages=(),
        children=(),
        total_count=0,
        unread_count=0,
        child_folder_count=None,
        parent=None,
    ):
        self._account = account
        self.name = name
        self._folder_class = folder_class
        self._messages = list(messages)
        self._children = list(children)
        self.total_count = total_count
        self.unread_count = unread_count
        self.child_folder_count = len(self._children) if child_folder_count is None else child_folder_count
        self.parent = parent
        for child in self._children:
            child.parent = self

    @property
    def absolute(self):
        names, folder = [], self
        while folder is not None:
            names.append(folder.name)
            folder = folder.parent
        return "/root" + "".join(f"/{n}" for n in reversed(names))

    def _walk(self):
        for child in self._children:
            yield child
            yield from child._walk()

    def walk(self):
        self._account.calls.append(("walk", self.name))
        return list(self._walk())

    def _glob(self, pattern):  # exchangelib's algorithm, without the root and ".." cases
        head, slash, rest = pattern.partition("/")
        tail = rest if slash else None
        if head == "**":
            yield from (c for c in self._walk() if fnmatch(c.name.lower(), (tail or "*").lower()))
            return
        for child in self._children:
            if fnmatch(child.name.lower(), head.lower()):
                yield from ([child] if tail is None else child._glob(tail))

    def glob(self, pattern):
        self._account.calls.append(("glob", self.name, pattern))
        return list(self._glob(pattern))

    def _tree(self):
        lines = [self.name]
        children = sorted(self._children, key=lambda c: c.name)
        for i, child in enumerate(children, start=1):
            last = i == len(children)
            for j, node in enumerate(child._tree().split("\n"), start=1):
                if j == 1:
                    lines.append(("└── " if last else "├── ") + node)
                else:
                    lines.append(("    " if last else "│   ") + node)
        return "\n".join(lines)

    def tree(self):
        self._account.calls.append(("tree", self.name))
        return self._tree()

    def __truediv__(self, other):
        self._account.calls.append(("/", self.name, other))
        return next(c for c in self._children if c.name.lower() == other.lower())

    @property
    def id(self):
        return f"AAMk/{self.name}"  # the same id on both sides, as ewsgraph gives EWS's form

    @property
    def folder_class(self):
        if self._account.flavor == "ewsgraph":
            raise UnsupportedField("Folder", "folder_class", reason="Graph mailFolder has no folder class")
        return self._folder_class

    def all(self):
        self._account.calls.append(("all", self.name))
        return FakeQuerySet(self._account, self._messages)

    def view(self, start, end):
        self._account.calls.append(("view", self.name, start, end))
        kept = [m for m in self._messages if _instant(m.start) < end and _instant(m.end) > start]
        return FakeQuerySet(self._account, kept)

    @property
    def children(self):
        self._account.calls.append(("children", self.name))
        return iter(self._children) if self._account.flavor == "exchangelib" else list(self._children)

    def __getattr__(self, name):
        self._account.violations.append(f"folder.{name}")
        raise AttributeError(name)


_COMPARE = {
    "lt": lambda a, b: a < b,
    "gt": lambda a, b: a > b,
    "lte": lambda a, b: a <= b,
    "gte": lambda a, b: a >= b,
}


def _matches(message, field, value, lookup=""):
    actual = getattr(message, field, None)
    if lookup == "exists":
        return (actual is not None) is value
    if isinstance(actual, list):  # categories: any value, ignoring case (as EWS)
        if lookup == "contains" and isinstance(value, list):
            return all(_matches(message, field, v) for v in value)
        if lookup in ("contains", "icontains"):
            fold = (lambda t: t) if lookup == "contains" else str.lower
            return any(fold(value) in fold(a) for a in actual)
        return any(isinstance(a, str) and a.lower() == str(value).lower() for a in actual)
    if lookup == "not":
        return not _matches(message, field, value)
    if lookup in ("contains", "icontains", "startswith", "istartswith", "iexact"):
        if not isinstance(actual, str):
            return False
        a, v = (actual.lower(), value.lower()) if lookup.startswith("i") else (actual, value)
        if lookup.endswith("contains"):
            return v in a
        if lookup.endswith("startswith"):
            return a.startswith(v)
        return a == v
    if lookup == "startswith":
        return isinstance(actual, str) and actual.startswith(value)
    if lookup in _COMPARE:
        return _COMPARE[lookup](_instant(actual), value)
    actual = getattr(actual, "email_address", actual)
    value = getattr(value, "email_address", value)
    if isinstance(actual, str) and isinstance(value, str):
        return actual.lower() == value.lower()
    return actual == value


class FakeQuerySet:
    def __init__(self, account, messages, only=None):
        self._account = account
        self._messages = list(messages)
        self._only = only

    def _new(self, messages=None, only=None):
        return FakeQuerySet(
            self._account,
            self._messages if messages is None else messages,
            self._only if only is None else only,
        )

    def _keep(self, message, kwargs):
        for key, value in kwargs.items():
            field, _, lookup = key.partition("__")
            assert lookup in ("", "exact", "iexact", "contains", "icontains", "startswith", "istartswith",
                              "not", "exists", *_COMPARE), key
            if not _matches(message, field, value, "" if lookup == "iexact" else lookup):
                return False
        return True

    def filter(self, *args, **kwargs):
        if args:  # a query string: the fake looks for it in the subject, ignoring case
            (query,) = args
            self._account.calls.append(("filter", query))
            return self._new([m for m in self._messages if query.lower() in (m.subject or "").lower()])
        self._account.calls.append(("filter", dict(kwargs)))
        return self._new([m for m in self._messages if self._keep(m, kwargs)])

    def exclude(self, **kwargs):
        self._account.calls.append(("exclude", dict(kwargs)))
        return self._new([m for m in self._messages if not self._keep(m, kwargs)])

    def order_by(self, *fields):
        self._account.calls.append(("order_by", fields))
        ordered = list(self._messages)
        for name in reversed(fields):
            field = name.lstrip("-")
            ordered.sort(
                key=lambda m, f=field: _instant(getattr(m, f)) if f in ("start", "end") else getattr(m, f),
                reverse=name.startswith("-"),
            )
        return self._new(ordered)

    def only(self, *fields):
        self._account.calls.append(("only", fields))
        return self._new(only=fields)

    def count(self):
        self._account.calls.append(("count",))
        return len(self._messages)

    def _project(self, message):
        if self._only is None:
            return message
        projected = FakeMessage(**{name: None for name in FIELDS})
        if self._account.flavor == "exchangelib":
            projected.is_read = False  # exchangelib's default for an unfetched is_read
        for name in self._only:
            setattr(projected, name, getattr(message, name, None))
        return projected

    def __iter__(self):
        for message in self._messages:
            yield self._project(message)

    def __getitem__(self, key):
        self._account.calls.append(("slice", key.start, key.stop))
        if self._account.flavor == "exchangelib":
            return islice(iter(self), key.start, key.stop)  # exchangelib returns an iterator
        return self._new(self._messages[key])

    def __getattr__(self, name):
        self._account.violations.append(f"queryset.{name}")
        raise AttributeError(name)


class FakeAccount:
    def __init__(self, flavor, rows=None, folders=None):
        assert flavor in ("exchangelib", "ewsgraph")
        self.flavor = flavor
        self.calls = []
        self.violations = []
        rows = dataset() if rows is None else rows
        convert = exchangelib_message if flavor == "exchangelib" else ewsgraph_message
        self.inbox = FakeFolder(self, "Inbox", messages=[convert(r) for r in rows])
        to_event = exchangelib_event if flavor == "exchangelib" else ewsgraph_event
        self.calendar = FakeFolder(self, "Calendar", messages=[to_event(r) for r in events()])
        self.contacts = FakeFolder(self, "Contacts", folder_class="IPF.Contact", messages=contacts(),
                                   children=[FakeFolder(self, "Clients", folder_class="IPF.Contact",
                                                        total_count=1)])
        folders = default_folders() if folders is None else folders
        def build(spec):
            spec = dict(spec)
            children = [build(c) for c in spec.pop("children", ()) if keep(c)]
            return FakeFolder(self, children=children, **spec)

        def keep(spec):  # Graph's mailFolders: mail folders only
            return flavor == "exchangelib" or spec.get("folder_class", "IPF.Note").startswith("IPF.Note")

        self.msg_folder_root = FakeFolder(
            self, "Top of Information Store", children=[build(f) for f in folders if keep(f)]
        )
        self.tasks = FakeFolder(self, "Tasks", folder_class="IPF.Task", messages=[])
        self.primary_smtp_address = "user@example.com"

    @property
    def rules(self):
        self.calls.append(("rules",))
        return []

    @property
    def protocol(self):
        return FakeProtocol(self)

    @property
    def oof_settings(self):
        from ewsgraph import OofSettings

        self.calls.append(("oof_settings",))
        return OofSettings(state="Disabled", external_audience="All")

    def __getattr__(self, name):
        self.violations.append(f"account.{name}")
        raise AttributeError(name)


class FakeProtocol:
    """account.protocol with get_free_busy_info(): the same views on both sides (ewsgraph's classes)."""

    def __init__(self, account):
        self._account = account

    def get_free_busy_info(self, accounts, start, end, merged_free_busy_interval=30,
                           requested_view="DetailedMerged"):
        from ewsgraph.errors import ErrorMailRecipientNotFound
        from ewsgraph.properties import CalendarEvent, CalendarEventDetails, FreeBusyView

        self._account.calls.append(("free_busy", len(accounts), merged_free_busy_interval))
        busy = CalendarEvent(start=start, end=start, busy_type="Busy",
                             details=CalendarEventDetails(subject="Planning", is_meeting=False))
        yield FreeBusyView(view_type=requested_view, merged="0020", calendar_events=[busy])
        for _ in accounts[1:]:
            yield ErrorMailRecipientNotFound("Unable to resolve e-mail address")

    def get_roomlists(self):
        from ewsgraph import RoomList

        self._account.calls.append(("rooms",))
        yield RoomList(name="Building 1", email_address="bldg1@example.com")

    def get_rooms(self, roomlist):
        from ewsgraph import Room

        yield Room(name="Room 4.1", email_address="room41@example.com")

    def resolve_names(self, names, **kwargs):
        from ewsgraph.errors import ErrorNameResolutionNoResults
        from ewsgraph.properties import Mailbox

        self._account.calls.append(("resolve_names",))
        name = names[0]
        if "nobody" in name:
            return [ErrorNameResolutionNoResults("No results were found.")]
        return [Mailbox(name="User", email_address="user@example.com", mailbox_type="Mailbox")]

    def expand_dl(self, address):
        from ewsgraph.properties import Mailbox

        self._account.calls.append(("expand_dl",))
        return [Mailbox(name="User", email_address="user@example.com", mailbox_type="Mailbox")]


def contacts():
    """Two contacts as both libraries read them (the entry classes compare by attributes)."""
    from ewsgraph.indexed_properties import EmailAddress, PhoneNumber

    return [
        FakeMessage(display_name="[ewsgraph-contact] Ada", given_name="Ada", surname="Lovelace",
                    email_addresses=[EmailAddress(label="EmailAddress1", email="ada@example.com")],
                    phone_numbers=[PhoneNumber(label="MobilePhone", phone_number="+1 333")]),
        FakeMessage(display_name="[ewsgraph-contact] Bob", given_name="Bob", surname=None,
                    email_addresses=None, phone_numbers=None),
    ]


def default_folders():
    return [
        {"name": "Inbox", "total_count": 6, "unread_count": 4, "child_folder_count": 0},
        {"name": "Sent Items", "total_count": 2, "unread_count": 0, "child_folder_count": 0},
        {"name": "Calendar", "folder_class": "IPF.Appointment", "total_count": 1,
         "children": [{"name": "Team", "folder_class": "IPF.Appointment"}]},
        {"name": "Contacts", "folder_class": "IPF.Contact"},
        {"name": "ewsgraph-tree", "children": [
            {"name": "Projects", "children": [{"name": "2026", "total_count": 2}, {"name": "archive"}]},
            {"name": "Receipts", "unread_count": 1, "total_count": 1},
        ]},
    ]
