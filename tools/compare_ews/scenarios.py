"""The comparison scenario as data: a list of named, read-only steps.

A step names a folder of the account, a kind and the query parts. The runner (compare.py) turns it
into the same exchangelib-style calls on both libraries:

    folder = getattr(account, step.folder)
    qs = folder.all()
    qs = qs.filter(search)           if search (a query string: EWS QueryString, Graph $search)
    qs = qs.filter(**filters)        if filters
    qs = qs.exclude(**exclude)       if exclude
    qs = qs.order_by(*order_by)      if order_by
    qs = qs.only(*query_only)        if only is not None (message_id is always added: it is the key)
    "items":   list(qs[:limit])      (or list(qs) without limit)
    "count":   qs.count()
    "folders": list(folder.children) (one level, keyed by folder name), or with listing="walk" /
               "glob": list(folder.walk()) / list(folder.glob(pattern)) (keyed by folder.absolute)
    "tree":    folder.tree() (the text)

`path` steps below the account folder first: folder / path[0] / path[1] ...

Nothing else is ever called, so a step cannot create, change or delete anything. To add a check,
append a Step to DEFAULT_SCENARIO (or build your own list and pass it to run_scenario). A filter
value that depends on the run (the mailbox, the --sender address) is written as Ref("name") and is
resolved from the run parameters.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from typing import Any

KINDS = ("items", "count", "folders", "tree", "freebusy", "oof", "rooms", "directory", "rules")
LISTINGS = ("children", "walk", "glob")

# Account attributes both libraries have and that are plain folders. A step may only name these.
FOLDERS = (
    "inbox", "sent", "drafts", "trash", "junk", "outbox", "msg_folder_root", "calendar", "contacts", "tasks",
)

# Fields compared for "items" steps unless the step says otherwise. message_id (internetMessageId) is
# the key of every item, so it is never in this list.
ITEM_FIELDS = (
    "subject",
    "sender",
    "author",
    "is_read",
    "datetime_received",
    "datetime_sent",
    "has_attachments",
)
# Content fields: what a program reads once it has found a message. Heavier than ITEM_FIELDS
# (exchangelib fetches every attachment's content with a request of its own), so one step only.
# normalize.py compares an HTML body by its visible text and an attachment by name, type, size,
# inline flag and the SHA-256 of its content.
DETAIL_FIELDS = (
    "subject",
    "importance",
    "categories",
    "to_recipients",
    "cc_recipients",
    "body",
    "attachments",
)
# Fields compared for "folders" steps; the folder name is the key.
FOLDER_FIELDS = ("total_count", "unread_count", "child_folder_count")
KEY_FIELD = "message_id"
# A "freebusy" step: account.protocol.get_free_busy_info() for the mailbox and an address without one,
# over FREE_BUSY_DAYS from the start of today (UTC), 60-minute intervals; compared per address.
FREE_BUSY_FIELDS = ("error", "view_type", "merged", "events", "working_hours", "timezone")
FREE_BUSY_DAYS = 14
# A "rooms" step: account.protocol.get_roomlists() and each list's get_rooms(), keyed by address.
ROOM_FIELDS = ("name", "kind", "rooms")
# A "directory" step: protocol.resolve_names() for each of DIRECTORY_NAMES ({mailbox} and {domain} are
# the test mailbox's) and protocol.expand_dl() for each of DIRECTORY_LISTS; keyed by the name.
DIRECTORY_FIELDS = ("results",)
DIRECTORY_NAMES = (
    "{mailbox}", "smtp:{mailbox}", "ewsgraph-dl", "smtp:ewsgraph-dl@{domain}", "[ewsgraph-contact]",
    "zz-ewsgraph-nobody",
)
DIRECTORY_LISTS = ("ewsgraph-dl@{domain}", "ewsgraph-dl-nested@{domain}")
# A "rules" step: account.rules, keyed by display name.
RULE_FIELDS = (
    "priority", "is_enabled", "is_not_supported", "is_in_error", "conditions", "exceptions", "actions",
)
# Tasks (account.tasks) are keyed by subject; every field both libraries read.
TASK_KEY = "subject"
TASK_FIELDS = (
    "body", "text_body", "importance", "categories", "status", "status_description", "is_complete",
    "percent_complete", "due_date", "start_date", "complete_date", "reminder_is_set", "reminder_due_by",
    "datetime_created", "last_modified_time", "has_attachments", "is_recurring", "recurrence", "total_work",
    "actual_work", "mileage", "billing_information", "sensitivity",
)
# An "oof" step reads account.oof_settings (read only: the step never sets it).
OOF_FIELDS = ("state", "external_audience", "start", "end", "internal_reply", "external_reply")
# Contacts are keyed by display_name (the seeded test contacts have unique ones); every mapped field.
CONTACT_KEY = "display_name"
CONTACT_FIELDS = (
    "display_name", "given_name", "middle_name", "surname", "nickname", "initials", "generation", "file_as",
    "company_name", "department", "job_title", "office", "profession", "manager", "assistant_name",
    "spouse_name", "business_homepage", "children", "birthday", "email_addresses", "im_addresses",
    "phone_numbers", "physical_addresses", "complete_name", "body", "categories",
)
# Calendar items have no message_id, and their ids differ between EWS and Graph: steps over the calendar
# key items by subject (the seeded test events have unique subjects).
CALENDAR_KEY = "subject"
CALENDAR_FIELDS = (
    "subject",
    "start",
    "end",
    "is_all_day",
    "location",
    "categories",
    "importance",
    "legacy_free_busy_status",
    "reminder_is_set",
    "reminder_minutes_before_start",
    "organizer",
    "body",
    "uid",
    "sensitivity",
    "required_attendees",
    "optional_attendees",
    "resources",
    "is_response_requested",
    "is_online_meeting",
)

# Recurring series (seeded with subjects "[ewsgraph-cal] Series ..."): the master's recurrence and
# occurrences, and what view() returns for each occurrence.
SERIES_FILTER = {"subject__startswith": "[ewsgraph-cal] Series"}
SERIES_FIELDS = (
    "subject",
    "start",
    "end",
    "type",
    "is_recurring",
    "recurrence",
    "first_occurrence",
    "last_occurrence",
    "modified_occurrences",
    "deleted_occurrences",
)
OCCURRENCE_FIELDS = (
    "subject",
    "start",
    "end",
    "is_all_day",
    "type",
    "is_recurring",
    "recurrence_id",
    "original_start",
    "my_response_type",
    "is_cancelled",
)
MEETING_MESSAGE_FILTER = {"subject__startswith": "[ewsgraph-cal]"}


@dataclass(frozen=True)
class Ref:
    """A filter value taken from the run parameters, e.g. Ref("sender")."""

    name: str


@dataclass(frozen=True)
class Step:
    name: str
    kind: str
    folder: str = "inbox"
    filters: Mapping[str, Any] = field(default_factory=dict)
    exclude: Mapping[str, Any] = field(default_factory=dict)
    order_by: tuple[str, ...] = ()
    only: tuple[str, ...] | None = None
    limit: int | None = None
    compare: tuple[str, ...] | None = None  # None: ITEM_FIELDS / the only() fields / FOLDER_FIELDS
    description: str = ""
    key: str = KEY_FIELD  # the field items are matched by between the two sides
    view: bool = False  # calendar.view(calendar_start, calendar_end) instead of all()
    listing: str = "children"  # "folders" steps: children, walk() or glob(pattern)
    pattern: str | None = None  # the glob() pattern
    path: tuple[str, ...] = ()  # subfolder names below `folder` (folder / name / ...)
    search: str | None = None  # filter("query string"); takes no other filters (as in exchangelib)

    def __post_init__(self) -> None:
        if not isinstance(self.name, str) or not self.name.strip():
            raise ValueError("a step needs a name")
        if self.kind not in KINDS:
            raise ValueError(f"step {self.name}: kind must be one of {KINDS}, not {self.kind!r}")
        if self.folder not in FOLDERS:
            raise ValueError(f"step {self.name}: folder must be one of {FOLDERS}, not {self.folder!r}")
        for attr in ("order_by", "only", "compare"):
            value = getattr(self, attr)
            if value is not None and (isinstance(value, str) or not all(isinstance(v, str) for v in value)):
                raise ValueError(f"step {self.name}: {attr} must be a tuple of field names")
        if self.limit is not None and (type(self.limit) is not int or self.limit < 0):
            raise ValueError(f"step {self.name}: limit must be a non-negative int")
        if self.kind != "items" and (self.order_by or self.only is not None or self.limit is not None):
            raise ValueError(f"step {self.name}: order_by, only and limit apply to 'items' steps only")
        if self.kind in ("folders", "tree") and (self.filters or self.exclude):
            raise ValueError(f"step {self.name}: a '{self.kind}' step takes no filters")
        if self.view and (self.folder != "calendar" or self.kind in ("folders", "tree")):
            raise ValueError(f"step {self.name}: view applies to 'items' and 'count' steps on the calendar")
        if self.kind == "tree" and (self.compare is not None or self.view):
            raise ValueError(f"step {self.name}: a 'tree' step takes no fields or view")
        if self.listing not in LISTINGS:
            raise ValueError(f"step {self.name}: listing must be one of {LISTINGS}, not {self.listing!r}")
        if self.listing != "children" and self.kind != "folders":
            raise ValueError(f"step {self.name}: listing applies to 'folders' steps only")
        if (self.listing == "glob") != isinstance(self.pattern, str):
            raise ValueError(f"step {self.name}: a glob listing needs a pattern, and only it takes one")
        if isinstance(self.path, str) or not all(isinstance(p, str) and p for p in self.path):
            raise ValueError(f"step {self.name}: path must be a tuple of folder names")
        if self.search is not None:
            if not isinstance(self.search, str) or not self.search:
                raise ValueError(f"step {self.name}: search must be a non-empty query string")
            if self.kind not in ("items", "count") or self.folder == "calendar" or self.view:
                raise ValueError(f"step {self.name}: search applies to mail 'items' and 'count' steps")
            if self.filters or self.exclude:
                raise ValueError(f"step {self.name}: a query string cannot be combined with filters")

    @property
    def folder_key(self) -> str:
        """What folders are matched by between the two sides: the name among siblings, else the path."""
        return "name" if self.listing == "children" else "absolute"

    @property
    def query_only(self) -> tuple[str, ...] | None:
        """The fields passed to only(): the step's fields with the key (message_id) first."""
        if self.only is None:
            return None
        return tuple(dict.fromkeys((self.key, *self.only)))

    @property
    def fields(self) -> tuple[str, ...]:
        """The fields compared between the two sides (ordered fields always included)."""
        if self.kind in ("count", "tree"):
            return ()
        if self.kind == "freebusy":
            return FREE_BUSY_FIELDS
        if self.kind == "oof":
            return OOF_FIELDS
        if self.kind == "rooms":
            return ROOM_FIELDS
        if self.kind == "directory":
            return DIRECTORY_FIELDS
        if self.kind == "rules":
            return RULE_FIELDS
        if self.kind == "folders":
            return self.compare if self.compare is not None else FOLDER_FIELDS
        if self.compare is not None:
            base = self.compare
        elif self.only is not None:
            base = self.only
        else:
            base = ITEM_FIELDS
        ordered = tuple(name.lstrip("-") for name in self.order_by)
        return tuple(name for name in dict.fromkeys((*base, *ordered)) if name != self.key)

    def resolved_filters(self, params: Mapping[str, Any], *, exclude: bool = False) -> dict[str, Any]:
        resolved = {}
        for key, value in (self.exclude if exclude else self.filters).items():
            if isinstance(value, Ref):
                if value.name not in params:
                    raise KeyError(f"step {self.name}: no run parameter {value.name!r} for filter {key}")
                value = params[value.name]
            resolved[key] = value
        return resolved


NEWEST_FIRST = ("-datetime_received",)
# The seeded folder tree (scratchpad seed_folders.py): no brackets in the name, so glob patterns can
# name it (fnmatch reads "[...]" as a character set).
TREE_SEED = "ewsgraph-tree"
# items overlapping the run's calendar window (run parameters calendar_start, calendar_end)
CALENDAR_OVERLAP = {"start__lt": Ref("calendar_end"), "end__gt": Ref("calendar_start")}

DEFAULT_SCENARIO: tuple[Step, ...] = (
    Step(
        "inbox_latest_50",
        "items",
        order_by=NEWEST_FIRST,
        limit=50,
        description="inbox: the 50 newest messages by datetime_received, default fields",
    ),
    Step(
        "inbox_unread_latest_50",
        "items",
        filters={"is_read": False},
        order_by=NEWEST_FIRST,
        limit=50,
        description="inbox: filter(is_read=False), 50 newest",
    ),
    Step(
        "inbox_from_sender_latest_50",
        "items",
        filters={"sender": Ref("sender")},
        order_by=NEWEST_FIRST,
        limit=50,
        description="inbox: filter(sender=<--sender, default the mailbox itself>), 50 newest",
    ),
    Step(
        "inbox_only_fields",
        "items",
        order_by=NEWEST_FIRST,
        only=("subject", "sender", "datetime_received"),
        limit=50,
        description="inbox: only(message_id, subject, sender, datetime_received), 50 newest",
    ),
    Step(
        "inbox_details_latest_50",
        "items",
        order_by=NEWEST_FIRST,
        limit=50,
        compare=DETAIL_FIELDS,
        description="inbox: 50 newest, content: importance, categories, to/cc, body, attachments",
    ),
    Step(
        "inbox_text_body_latest_50",
        "items",
        order_by=NEWEST_FIRST,
        limit=50,
        compare=("subject", "text_body"),
        description="inbox: 50 newest, text_body (the body as the server's plain text), exactly",
    ),
    Step(
        "inbox_headers_latest_50",
        "items",
        order_by=NEWEST_FIRST,
        limit=50,
        compare=(
            "subject",
            "headers",
            "received_by",
            "conversation_id",
            "in_reply_to",
            "references",
            "conversation_topic",
            "unique_body",
            "web_client_read_form_query_string",
        ),
        description="inbox: 50 newest, internet headers (in order) and received_by",
    ),
    Step(
        "inbox_only_headers",
        "items",
        order_by=NEWEST_FIRST,
        only=("subject", "headers", "received_by"),
        limit=20,
        description="inbox: only(message_id, subject, headers, received_by), 20 newest",
    ),
    Step(
        "inbox_only_text_body",
        "items",
        order_by=NEWEST_FIRST,
        only=("subject", "text_body"),
        limit=20,
        description="inbox: only(message_id, subject, text_body), 20 newest",
    ),
    Step("inbox_count", "count", description="inbox: all().count()"),
    Step(
        "inbox_unread_count",
        "count",
        filters={"is_read": False},
        description="inbox: filter(is_read=False).count()",
    ),
    Step(
        "inbox_from_sender_count",
        "count",
        filters={"sender": Ref("sender")},
        description="inbox: filter(sender=<--sender>).count()",
    ),
    Step(
        "msg_folder_root_children",
        "folders",
        folder="msg_folder_root",
        description="msg_folder_root.children, one level: names and item counts",
    ),
    Step(
        "calendar_view",
        "items",
        folder="calendar",
        view=True,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=CALENDAR_FIELDS,
        description="calendar.view(window) by start: times, all-day dates, location, categories, body text",
    ),
    Step(
        "calendar_view_only",
        "items",
        folder="calendar",
        view=True,
        only=("start", "end", "is_all_day"),
        key=CALENDAR_KEY,
        description="calendar.view(window).only(subject, start, end, is_all_day)",
    ),
    Step(
        "calendar_view_text_body",
        "items",
        folder="calendar",
        view=True,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=("text_body",),
        description="calendar.view(window): text_body of every event and occurrence, exactly",
    ),
    Step(
        "calendar_overlap",
        "items",
        folder="calendar",
        filters=CALENDAR_OVERLAP,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=CALENDAR_FIELDS,
        description="calendar.filter(start < window end, end > window start), by start",
    ),
    Step(
        "calendar_overlap_count",
        "count",
        folder="calendar",
        filters=CALENDAR_OVERLAP,
        description="calendar.filter(start < window end, end > window start).count()",
    ),
    Step(
        "calendar_attachments",
        "items",
        folder="calendar",
        view=True,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=("attachments",),
        description="calendar.view(window): each event's attachments, in order (files by content hash)",
    ),
    Step(
        "calendar_free_busy",
        "freebusy",
        folder="calendar",
        description="protocol.get_free_busy_info(mailbox, unknown address; 14 days): merged, events, hours",
    ),
    Step("oof_settings", "oof", description="account.oof_settings: state, audience, window, replies (read)"),
    Step("rooms", "rooms", description="account.protocol.get_roomlists() and get_rooms() of each list"),
    Step(
        "directory",
        "directory",
        description="resolve_names() of the mailbox, lists, contacts, no match; expand_dl() of test lists",
    ),
    Step(
        "inbox_rules", "rules", description="account.rules: conditions, exceptions and actions of each rule"
    ),
    Step(
        "tasks_all",
        "items",
        folder="tasks",
        order_by=("-datetime_created",),
        key=TASK_KEY,
        compare=TASK_FIELDS,
        description="tasks.all() newest first: Microsoft To Do tasks, every field both libraries read",
    ),
    Step(
        "contacts_all",
        "items",
        folder="contacts",
        order_by=("display_name",),
        key=CONTACT_KEY,
        compare=CONTACT_FIELDS,
        description="contacts.all() by display_name: names, e-mail / IM / phone / postal entries, notes",
    ),
    Step("contacts_count", "count", folder="contacts", description="contacts.all().count()"),
    # ids: Graph's are EWS's in another base64 alphabet; ewsgraph gives EWS's form (ewsgraph._ids)
    Step(
        "inbox_ids_latest_50",
        "items",
        order_by=NEWEST_FIRST,
        limit=50,
        compare=("id", "changekey", "parent_folder_id"),
        description="inbox: 50 newest, id, changekey and parent_folder_id exactly",
    ),
    Step(
        "calendar_view_ids",
        "items",
        folder="calendar",
        view=True,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=("id", "changekey"),
        description="calendar.view(window): id and changekey of every event and occurrence",
    ),
    Step(
        "contacts_ids",
        "items",
        folder="contacts",
        order_by=("display_name",),
        key=CONTACT_KEY,
        compare=("id", "changekey"),
        description="contacts.all(): id and changekey",
    ),
    Step(
        "msg_folder_root_children_ids",
        "folders",
        folder="msg_folder_root",
        compare=("id",),
        description="msg_folder_root.children: folder ids",
    ),
    Step(
        "contacts_filtered",
        "items",
        folder="contacts",
        filters={"display_name__startswith": "[ewsgraph-contact]"},
        order_by=("-display_name",),
        key=CONTACT_KEY,
        compare=("given_name", "surname", "company_name", "email_addresses"),
        description="contacts.filter(display_name__startswith=...).order_by('-display_name')",
    ),
    Step(
        "contacts_only",
        "items",
        folder="contacts",
        only=("given_name", "surname", "phone_numbers"),
        key=CONTACT_KEY,
        description="contacts.all().only(given_name, surname, phone_numbers)",
    ),
    Step(
        "contacts_children",
        "folders",
        folder="contacts",
        compare=("total_count",),
        description="contacts.children: subfolder names and contact counts (EWS lists hidden ones too)",
    ),
    Step(
        "calendar_view_occurrences",
        "items",
        folder="calendar",
        view=True,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=OCCURRENCE_FIELDS,
        description="calendar.view(window): type, is_recurring, recurrence_id, original_start, responses",
    ),
    Step(
        "calendar_series_masters",
        "items",
        folder="calendar",
        filters=SERIES_FILTER,
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=SERIES_FIELDS,
        description="series masters: recurrence, first/last/modified/deleted occurrences",
    ),
    Step(
        "calendar_children",
        "folders",
        folder="calendar",
        description="calendar.children: the other calendars, names and item counts",
    ),
    Step(
        "inbox_meeting_messages",
        "items",
        filters=MEETING_MESSAGE_FILTER,
        order_by=NEWEST_FIRST,
        compare=("subject", "class", "is_read"),
        description="inbox meeting messages: MeetingRequest and MeetingCancellation classes",
    ),
    Step(
        "inbox_subject_contains_case",
        "items",
        filters={"subject__contains": "Invoice"},
        order_by=NEWEST_FIRST,
        compare=("subject",),
        description="subject__contains='Invoice': matches case (not 'invoice'), with order_by",
    ),
    Step(
        "inbox_subject_icontains",
        "items",
        filters={"subject__icontains": "INVOICE"},
        order_by=NEWEST_FIRST,
        compare=("subject",),
        description="subject__icontains='INVOICE'",
    ),
    Step(
        "inbox_subject_startswith_case_count",
        "count",
        filters={"subject__startswith": "[EWSGRAPH-COMPARE]"},
        description="subject__startswith in the wrong case: none (EWS matches case)",
    ),
    Step(
        "inbox_subject_istartswith_count",
        "count",
        filters={"subject__istartswith": "[EWSGRAPH-COMPARE]"},
        description="subject__istartswith in another case",
    ),
    Step(
        "inbox_subject_exact_vs_iexact",
        "items",
        filters={"subject__iexact": "[ewsgraph-compare] EMPTY BODY"},
        exclude={"subject__exact": "[ewsgraph-compare] EMPTY BODY"},
        compare=("subject",),
        description="iexact finds the message, exclude(__exact) in the wrong case keeps it",
    ),
    Step(
        "inbox_exclude_contains",
        "items",
        exclude={"subject__contains": "compare"},
        order_by=NEWEST_FIRST,
        compare=("subject", "is_read"),
        description="exclude(subject__contains='compare'): the messages without it",
    ),
    Step(
        "inbox_exclude_read_or_categories",
        "items",
        filters={"categories__exists": False},
        exclude={"is_read": True},
        order_by=NEWEST_FIRST,
        compare=("subject", "is_read", "categories"),
        description="filter(categories__exists=False).exclude(is_read=True)",
    ),
    Step(
        "inbox_categories_contains_count",
        "count",
        filters={"categories__contains": ["blue category"]},
        description="categories__contains=[...] (list: every value present, any case)",
    ),
    Step(
        "inbox_categories_substring_count",
        "count",
        filters={"categories__contains": "Blue"},
        description="categories__contains='Blue' (a string: part of a category name, case)",
    ),
    Step(
        "inbox_body_contains_count",
        "count",
        filters={"body__contains": "This"},
        description="body__contains='This'",
    ),
    Step(
        "inbox_not_count",
        "count",
        filters={"importance__not": "Normal", "has_attachments__not": True},
        description="importance__not, has_attachments__not",
    ),
    Step(
        "calendar_contains_exclude",
        "items",
        folder="calendar",
        filters={"subject__contains": "[ewsgraph-cal] Series"},
        exclude={"subject__icontains": "MONTHLY"},
        order_by=("start",),
        key=CALENDAR_KEY,
        compare=("subject", "start"),
        description="calendar: subject__contains, exclude(subject__icontains) (Graph's /events has no not())",
    ),
    # Query strings (EWS QueryString in AQS, Graph $search in KQL). Graph cannot sort, skip or count
    # next to $search: ewsgraph does order_by(), slices and count() on Graph's result.
    Step(
        "inbox_search_word_newest",
        "items",
        search="compare",
        order_by=NEWEST_FIRST,
        compare=("subject",),
        description="filter('compare'): a word in subject, body or sender, newest first",
    ),
    Step(
        "inbox_search_first_three",
        "items",
        search="compare",
        limit=3,
        compare=("subject",),
        description="filter('compare')[:3]: the first three in the server's own order (newest first)",
    ),
    Step(
        "inbox_search_or_by_subject",
        "items",
        search="subject:Invoice OR subject:notes",
        order_by=("subject",),
        compare=("subject",),
        description="filter('subject:Invoice OR subject:notes').order_by('subject')",
    ),
    Step(
        "inbox_search_by_subject",
        "items",
        search="subject:compa*",
        order_by=("subject",),
        compare=("subject",),
        description="filter('subject:compa*').order_by('subject'): a prefix, sorted by text",
    ),
    Step(
        "inbox_search_importance_top",
        "items",
        search="compare",
        order_by=("-importance", "-datetime_received"),
        limit=5,
        compare=("subject", "importance"),
        description="filter('compare').order_by('-importance', '-datetime_received')[:5]",
    ),
    Step(
        "inbox_search_attachments_then_subject",
        "items",
        search="compare",
        order_by=("has_attachments", "-subject"),
        compare=("subject", "has_attachments"),
        description="filter('compare').order_by('has_attachments', '-subject'): ties as EWS breaks them",
    ),
    Step(
        "inbox_search_count",
        "count",
        search="compare",
        description="filter('compare').count()",
    ),
    Step(
        "inbox_search_quoted_count",
        "count",
        search='subject:"Plain text"',
        description="filter('subject:\"Plain text\"').count(): a phrase in quotes",
    ),
    Step(
        "inbox_search_attachments_count",
        "count",
        search="hasattachments:true",
        description="filter('hasattachments:true').count()",
    ),
    Step(
        "msg_folder_root_walk",
        "folders",
        folder="msg_folder_root",
        listing="walk",
        description="msg_folder_root.walk(): every mail folder at any depth, by path, with item counts",
    ),
    Step(
        "inbox_walk",
        "folders",
        listing="walk",
        description="inbox.walk(): the subfolders of the inbox at any depth",
    ),
    Step(
        "tree_glob_two_levels",
        "folders",
        folder="msg_folder_root",
        listing="glob",
        pattern=f"{TREE_SEED}/*/*",
        description=f"msg_folder_root.glob('{TREE_SEED}/*/*'): two levels below the seeded tree",
    ),
    Step(
        "tree_glob_any_depth",
        "folders",
        folder="msg_folder_root",
        listing="glob",
        pattern="**/*a*",
        description="msg_folder_root.glob('**/*a*'): names with an 'a' at any depth, case-insensitive",
    ),
    Step(
        "tree_text",
        "tree",
        folder="msg_folder_root",
        path=(TREE_SEED,),
        description=f"(msg_folder_root / '{TREE_SEED}').tree(): the drawn tree",
    ),
)


def validate_scenario(steps: Iterable[Step]) -> tuple[Step, ...]:
    steps = tuple(steps)
    if not steps:
        raise ValueError("the scenario has no steps")
    seen: set[str] = set()
    for step in steps:
        if not isinstance(step, Step):
            raise TypeError(f"a scenario holds Step objects, not {type(step).__name__}")
        if step.name in seen:
            raise ValueError(f"two steps are named {step.name!r}")
        seen.add(step.name)
    return steps


def select_steps(steps: Iterable[Step], names: Iterable[str]) -> tuple[Step, ...]:
    """The steps with these names, in scenario order. KeyError names the unknown ones."""
    steps = tuple(steps)
    wanted = [name for name in names if name]
    unknown = sorted(set(wanted) - {step.name for step in steps})
    if unknown:
        raise KeyError(f"unknown step(s): {', '.join(unknown)}")
    return tuple(step for step in steps if step.name in wanted)
