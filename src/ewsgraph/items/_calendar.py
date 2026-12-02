"""CalendarItem: create, update, delete and refresh events through Microsoft Graph.

Meeting mail. Graph mails attendees by itself, and this cannot be turned off. Checked on a tenant
11.11.2026 with a non-existent attendee inside the tenant, looking at Sent Items:
- creating an event with attendees sends invitations;
- an organizer's update of categories, reminder or show-as sends nothing; changing the subject sends
  an update (so does any other meeting field, presumably: start, end, location, body, attendees);
- an organizer's DELETE and permanentDelete both send cancellations.
exchangelib sends no meeting mail unless asked (send_meeting_invitations=SEND_TO_NONE,
send_meeting_cancellations=SEND_TO_NONE). So when an operation would make Graph mail attendees and
the caller did not ask for that, ewsgraph raises UnsupportedFeature before any write. Passing
SEND_TO_ALL_AND_SAVE_COPY (or SEND_ONLY_TO_ALL) states that the mail is wanted.
Not checked: an attendee's own copy of a meeting. Graph documents cancellations only for the
organizer, so ewsgraph lets an attendee delete or update theirs.

A retried create sends the same transactionId, and Graph returns the event it already made (checked
11.11.2026: same id, one event).

Deleting (checked 11.11.2026): DELETE moves an event to Deleted Items, so it is exchangelib's
move_to_trash(). permanentDelete puts it in the purges folder, as exchangelib's delete() (hard delete)
does. Graph has no soft delete for events.

Bodies. Graph returns event bodies as HTML, also for an event whose body is plain text: Exchange
converts it and marks the HTML with "<!-- converted from text -->". exchangelib returns that body as
the plain-text Body it is. The conversion loses tabs, \n against \r\n, and so on, so the text cannot be
rebuilt from the HTML. Graph returns the exact text with Prefer: outlook.body-content-type="text"
(checked 11.11.2026). So for such an event, the first read of item.body makes one GET for the text.
Iterating events without reading body costs nothing extra.

All-day events: exchangelib gives EWSDate values, and its end is the last day itself (Graph's end
is the midnight after it). Graph stores all-day events at UTC midnight, whatever zone is sent.

Attachments (item.attachments, attach(), detach(): AttachmentsMixin, as on Message; checked on a
tenant 14.11.2026). Graph drops attachments sent inline with POST /events (201, the event has none),
so save() creates the event first and then each attachment (POST, or an upload session for a large
file). Graph sends invitations as soon as an event with attendees is created, and an invitation
carries only the attachments the event has by then, while exchangelib's CreateItem sends them with
the invitation. So a new meeting with attachments is created without its attendees, the attachments
are added, and a PATCH of the attendees then sends the invitations, with the attachments. Adding or
deleting an attachment of an existing meeting mails nobody, as EWS CreateAttachment and
DeleteAttachment do not. On a saved event save() uploads pending attachments before its PATCH, so a
meeting update Graph mails carries them. Reading them needs Calendars.Read, changing them
Calendars.ReadWrite.
"""

from __future__ import annotations

import datetime as dt
import warnings
from copy import deepcopy
from uuid import uuid4

from .._ids import path_id
from ..attachments._upload import validate as validate_attachments
from ..constants import (
    ALL_OCCURRENCES,
    AUTO_RESOLVE,
    SEND_AND_SAVE_COPY,
    SEND_MEETING_CANCELLATIONS_CHOICES,
    SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES,
    SEND_ONLY_TO_ALL,
    SEND_ONLY_TO_CHANGED,
    SEND_TO_ALL_AND_SAVE_COPY,
    SEND_TO_CHANGED_AND_SAVE_COPY,
)
from ..contracts import GraphRequest
from ..errors import (
    ErrorAccessDenied,
    ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange,
    ErrorCalendarOccurrenceIsDeletedFromRecurrence,
    TransportError,
    UnsupportedFeature,
    mark_outcome_unknown,
)
from ..fields import EWSDate, EWSDateTime
from . import _series
from ._permissions import missing_permission

# one Graph list (attendees, by type): exchangelib's three fields
ATTENDEE_FIELDS = ("required_attendees", "optional_attendees", "resources")
# Fields only the mailbox owner sees: an organizer may change them without Graph mailing anyone.
PERSONAL_FIELDS = frozenset(
    {"categories", "reminder_is_set", "reminder_minutes_before_start", "legacy_free_busy_status"}
)
TO_ALL = frozenset({SEND_ONLY_TO_ALL, SEND_TO_ALL_AND_SAVE_COPY})
TO_CHANGED = frozenset({SEND_ONLY_TO_CHANGED, SEND_TO_CHANGED_AND_SAVE_COPY})
CONVERTED_FROM_TEXT = "<!-- converted from text -->"
_UNREAD = object()  # snapshot value of a text body not fetched yet: unchanged until read or set
PERMISSION = "Calendars.ReadWrite"


def _all_day_date(name, value):
    """A datetime on an all-day event, as exchangelib's EWS rounds it: start to the midnight before,
    end to the midnight after (so an end at midnight means the day before is the last one)."""
    if name == "end":
        value = value - dt.timedelta(microseconds=1)
    return EWSDate.from_date(value.date())


class CalendarItemMixin:
    def __init__(self, *args, **kwargs):
        self._text_body_pending = False
        super().__init__(*args, **kwargs)
        self._snapshot = None  # field values as last read from or written to Graph
        self._transaction_id = None  # Graph's transactionId: saving again does not create a twin
        self._series_master_id = None  # Graph's seriesMasterId of an occurrence or exception
        self._occurrence_of = None  # (master id, index) of master.occurrence(index), until resolved
        self._series_cache = {}  # first/last/modified/deleted occurrences, read once per item

    @property
    def body(self):
        if self._text_body_pending:
            self._fetch_text_body()
        return self._body

    @body.setter
    def body(self, value):
        self._text_body_pending = False
        self._body = value

    def _fetch_text_body(self):
        """The exact plain text of a body Graph sent as HTML converted from text (one GET)."""
        params = {"$select": "body"}
        headers = {"Prefer": 'outlook.body-content-type="text"'}
        data = self._call("GET", self._event_path(), params=params, headers=headers).json or {}
        text = (data.get("body") or {}).get("content")
        from ..fields import Body

        self._text_body_pending = False
        self._body = Body(text) if text else None  # empty means None, as in exchangelib
        if self._snapshot is not None and self._snapshot.get("body") is _UNREAD:
            self._snapshot["body"] = deepcopy(self._body)

    def _raw(self, name):
        """A field value without fetching a pending text body."""
        if name == "body" and self._text_body_pending:
            return _UNREAD
        return getattr(self, name)

    # --- reading ------------------------------------------------------------------------------

    @classmethod
    def default_select(cls):
        return super().default_select() + ("seriesMasterId",)

    @classmethod
    def from_graph(cls, data, **kwargs):
        item = super().from_graph(data, **kwargs)
        item._series_master_id = data.get("seriesMasterId")
        if data.get("type") in ("singleInstance", "seriesMaster"):
            item.recurrence_id = item.original_start = None  # EWS has them on occurrences only
        item._dates_for_all_day()
        body = item._body
        if isinstance(body, str) and CONVERTED_FROM_TEXT in body and item.id and item.account is not None:
            item._text_body_pending = True  # the HTML stays in _body; body reads the text
        item._remember()
        return item

    def _dates_for_all_day(self):
        if not self.is_all_day:
            return
        if isinstance(self.start, dt.datetime):
            self.start = EWSDate.from_date(self.start.date())
        if isinstance(self.end, dt.datetime):
            self.end = EWSDate.from_date((self.end - dt.timedelta(days=1)).date())

    def _field_names(self):
        return type(self).field_names()

    def _remember(self, names=None):
        if self._snapshot is None:
            self._snapshot = {}
        for name in names or self._field_names():
            value = self._raw(name)
            self._snapshot[name] = value if value is _UNREAD else deepcopy(value)

    def refresh(self):
        self._require_id("refresh()")
        params = self.read_params()
        data = self._call("GET", self._event_path(), params=params).json or {}
        fresh = type(self).from_graph(data, account=self.account, folder=self.folder)
        self._series_master_id, self._series_cache = fresh._series_master_id, {}
        for name in self._field_names():
            if name != "body":
                setattr(self, name, getattr(fresh, name))
        self._body, self._text_body_pending = fresh._body, fresh._text_body_pending
        self.changekey = fresh.changekey or self.changekey
        self._loaded, self._snapshot = fresh._loaded, fresh._snapshot
        self._attachment_state().loaded_for = None  # the next read of attachments lists them again
        return self

    # --- writing ------------------------------------------------------------------------------

    def to_graph(self, fields=None):
        result = super().to_graph(fields)
        if self.is_all_day:
            for name in ("start", "end"):
                value = getattr(self, name)
                if isinstance(value, dt.datetime) and self.get_field(name).graph_property in result:
                    result.update(self.get_field(name).to_graph(_all_day_date(name, value)))
        return result

    def save(
        self, update_fields=None, conflict_resolution=AUTO_RESOLVE, send_meeting_invitations="SendToNone"
    ):
        if conflict_resolution != AUTO_RESOLVE:
            raise UnsupportedFeature(
                f"conflict_resolution={conflict_resolution!r} is not supported: Graph always applies the "
                "change (exchangelib's AUTO_RESOLVE).",
                replacement="the default conflict_resolution=AUTO_RESOLVE",
            )
        if send_meeting_invitations not in SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES:
            raise ValueError(f"Invalid send_meeting_invitations value {send_meeting_invitations!r}")
        self._require_account()
        if not self.id and self._occurrence_of:
            self._resolve_occurrence()
        if self.id:
            self._update(update_fields, send_meeting_invitations)
        else:
            if update_fields:
                raise ValueError("'update_fields' is only valid for updates")
            self._create(send_meeting_invitations)
        return self

    def _uid_refusal(self):
        """exchangelib creates an event with a UID of the caller's; Graph cannot (iCalUId is read-only)."""
        if self.uid is None:
            return None
        return UnsupportedFeature(
            "CalendarItem(uid=...) cannot be saved: Graph gives every new event an iCalUId of its own, and "
            "a UID cannot be set.",
            reason="Graph's event.iCalUId is read-only (Graph v1.0 has no writable UID)",
            replacement="save without uid and keep item.uid as read back, to find the event again",
        )

    def _create(self, send):
        refusal = self._uid_refusal()
        if refusal is not None:
            raise refusal
        if self.start is None or self.end is None:
            raise ValueError("A CalendarItem needs 'start' and 'end' to be saved")
        if self._attendees() and send not in TO_ALL:
            raise self._meeting_mail_refusal(
                "save()",
                "invitations",
                "Graph sends them to every attendee when it creates an event with attendees",
                "save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)",
            )
        pending = self._attachments_to_send()
        if pending:
            validate_attachments(pending)  # every check before the first write
        # Graph would invite at once, without the attachments: the attendees come after them
        invite_later = bool(pending) and bool(self._attendees())
        body = self.to_graph()
        if invite_later:
            body.pop(self.get_field(ATTENDEE_FIELDS[0]).graph_property, None)
        self._transaction_id = self._transaction_id or str(uuid4())
        body["transactionId"] = self._transaction_id
        folder_path = getattr(self.folder, "events_path", None) or self.account.calendar.events_path
        note = (
            "The event may have been created. Saving this same object again sends the same transactionId, "
            "which Graph uses to avoid a duplicate."
        )
        try:
            response = self._call("POST", folder_path, json=body)
        except TransportError as exc:
            if exc.outcome_unknown:
                mark_outcome_unknown(exc, note)
            raise
        data = response.json or {}
        if not data.get("id"):
            raise mark_outcome_unknown(
                TransportError("Graph did not return an ID for the created event"), note
            )
        self.id, self.changekey = data["id"], data.get("changeKey")
        self._loaded = frozenset(self._field_names())  # what we wrote is the whole state, None is empty
        self._remember()
        if not pending:
            self._attachment_state().loaded_for = self.id  # a new event has none: reading them costs nothing
            return
        if invite_later:
            for name in ATTENDEE_FIELDS:
                self._snapshot[name] = None  # not on the server yet: a later save() still invites
        try:
            if invite_later:
                self._update(list(ATTENDEE_FIELDS), send)  # uploads the attachments, then invites
            else:
                self._upload_pending_attachments()
        except BaseException:
            what = "adding its attachments" + (" and then its attendees" if invite_later else "")
            invited = " Its attendees may not be on it yet, nor invited." if invite_later else ""
            warnings.warn(
                f"CalendarItem {self.id} was created, but {what} failed.{invited} "
                "save() again, with the same send_meeting_invitations, finishes it.",
                UserWarning,
                stacklevel=3,
            )
            raise
        self._attachment_state().loaded_for = self.id  # the server has exactly these

    def _changed_names(self):
        changed = []
        for name in self._field_names():
            if self.get_field(name).read_only:
                continue
            value = self._raw(name)
            if value is _UNREAD:
                continue  # a text body nobody read or set has not changed
            if self._snapshot is None:
                if value is not None:
                    changed.append(name)
                continue
            old = self._snapshot.get(name)
            if value != old or type(value) is not type(old):
                changed.append(name)
        return changed

    def _update(self, update_fields, send):
        names = list(update_fields) if update_fields else self._changed_names()
        body = self.to_graph(names) if names else {}
        meeting_fields = set(names) - PERSONAL_FIELDS if body else set()
        if meeting_fields:
            if send in TO_CHANGED and meeting_fields - set(ATTENDEE_FIELDS) and self._organizes_meeting():
                listed = ", ".join(sorted(meeting_fields - set(ATTENDEE_FIELDS)))
                raise self._meeting_mail_refusal(
                    "save()",
                    "an update to every attendee",
                    f"Graph mails all attendees when {listed} change(s), not only the changed ones",
                    "save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)",
                )
            if send not in TO_ALL | TO_CHANGED and self._organizes_meeting():
                raise self._meeting_mail_refusal(
                    "save()",
                    "a meeting update",
                    f"Graph mails attendees when the organizer changes {', '.join(sorted(meeting_fields))}",
                    "save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)",
                )
        if meeting_fields and send in TO_ALL | TO_CHANGED:
            self._attachments_to_send()  # UnconfirmedAttachmentError: settle it before attendees are mailed
        self._upload_pending_attachments()  # before the PATCH: a meeting update Graph mails carries them
        if not body:
            return
        data = self._call("PATCH", self._event_path(), json=body).json or {}
        self.changekey = data.get("changeKey", self.changekey)
        self._remember(
            names
            + [n for n in ATTENDEE_FIELDS if n not in names and self.get_field(n).graph_property in body]
        )

    # --- deleting -----------------------------------------------------------------------------

    def delete(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences=ALL_OCCURRENCES,
        suppress_read_receipts=True,
    ):
        """exchangelib's hard delete: Graph's permanentDelete (the event goes to the purges folder)."""
        self._delete("delete()", "permanentDelete", send_meeting_cancellations, affected_task_occurrences)
        self.folder = None

    def move_to_trash(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences=ALL_OCCURRENCES,
        suppress_read_receipts=True,
    ):
        """Graph's DELETE: the event goes to Deleted Items."""
        self._delete("move_to_trash()", "DELETE", send_meeting_cancellations, affected_task_occurrences)
        self.folder = self.account.trash

    def soft_delete(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences=ALL_OCCURRENCES,
        suppress_read_receipts=True,
    ):
        raise UnsupportedFeature(
            "CalendarItem.soft_delete() is not supported: Graph has no soft delete for events. DELETE moves "
            "an event to Deleted Items and permanentDelete purges it.",
            replacement="move_to_trash() or delete()",
        )

    def _delete(self, operation, how, send, affected_task_occurrences):
        self._require_id(operation)
        if send not in SEND_MEETING_CANCELLATIONS_CHOICES:
            raise ValueError(f"Invalid send_meeting_cancellations value {send!r}")
        if affected_task_occurrences != ALL_OCCURRENCES:
            raise UnsupportedFeature(
                "affected_task_occurrences applies to tasks, not to calendar items",
                replacement="the default ALL_OCCURRENCES",
            )
        if send not in TO_ALL and self._organizes_meeting(after_change=False):
            raise self._meeting_mail_refusal(
                operation,
                "cancellations",
                "Graph sends them to every attendee when the organizer deletes a "
                "meeting, permanently or to Deleted Items",
                f"{operation[:-2]}(send_meeting_cancellations=SEND_TO_ALL_AND_SAVE_COPY)",
            )
        if how == "DELETE":
            self._call("DELETE", self._event_path())
        else:
            self._call("POST", self._event_path() + "/permanentDelete")
        self.id = self.changekey = None

    # --- recurring series -----------------------------------------------------------------------

    def occurrence(self, index):
        """The index-th occurrence (1-based) of this series master, counted as EWS counts it: deleted
        occurrences keep their place. As in exchangelib, nothing is fetched here; refresh() loads it,
        and save() and delete() work on it directly."""
        if type(index) is not int or index < 1:
            raise ValueError(f"'index' must be a positive integer, not {index!r}")
        self._require_id("occurrence()")
        item = type(self)(account=self.account, folder=self.folder)
        item._occurrence_of = (self.id, index)
        item._series_master_id = self.id
        return item

    def attach(self, *atts, attachments=None):
        """exchangelib: an occurrence from master.occurrence(index) takes attachments at once."""
        if not self.id and getattr(self, "_occurrence_of", None) and self.account:
            self._resolve_occurrence()
        return super().attach(*atts, attachments=attachments)

    def recurring_master(self):
        """The series master of this occurrence or exception. As in exchangelib, nothing is fetched
        until refresh()."""
        self._require_account()
        master_id = self._series_master_id
        if master_id is None and self.id:
            data = self._call("GET", self._event_path(), params={"$select": "seriesMasterId"}).json or {}
            master_id = data.get("seriesMasterId")
        if master_id is None:
            raise ValueError("recurring_master() needs an occurrence or exception of a recurring series")
        return type(self)(account=self.account, folder=self.folder, id=master_id)

    def _series(self):
        if "series" not in self._series_cache:
            known = self._loaded_type()
            if known is not None and known != "RecurringMaster":
                self._series_cache["series"] = None
            else:
                self._require_id("occurrence fields")
                self._series_cache["series"] = _series.load_series(self)
        return self._series_cache["series"]

    def _loaded_type(self):
        if "type" in self._loaded:
            return self.type
        return None if self.id else "Single"

    def _occurrence_from(self, row, cls):
        from ..recurrence import Occurrence

        start, end = (self.get_field(name).from_graph(row) for name in ("start", "end"))
        original = row.get("originalStart")
        return (cls or Occurrence)(
            id=row.get("id"),
            changekey=row.get("changeKey"),
            start=start,
            end=end,
            original_start=EWSDateTime.from_string(original) if original else None,
        )

    def _cached(self, name, compute):
        if name not in self._series_cache:
            series = self._series()
            self._series_cache[name] = None if series is None else compute(series)
        return self._series_cache[name]

    @property
    def first_occurrence(self):
        """The first occurrence of a series master (None on other items). Graph: one instances request."""
        from ..recurrence import FirstOccurrence

        def compute(series):
            end = series.end or series.start + _series.WINDOW
            rows = _series.instances(self, series.start, end, order="start/dateTime", top=1)
            return next((self._occurrence_from(r, FirstOccurrence) for r in rows), None)

        return self._cached("first_occurrence", compute)

    @property
    def last_occurrence(self):
        """The last occurrence of a series master; None for a series without end, as in EWS."""
        from ..recurrence import LastOccurrence

        def compute(series):
            if series.end is None:
                return None
            rows = _series.instances(self, series.start, series.end, order="start/dateTime desc", top=1)
            return next((self._occurrence_from(r, LastOccurrence) for r in rows), None)

        return self._cached("last_occurrence", compute)

    @property
    def modified_occurrences(self):
        """Occurrences changed on their own (exceptions), by original start; None if there are none."""

        def compute(series):
            window = series.modified_window()
            if window is None:
                return None
            rows = [r for r in _series.instances(self, *window) if r.get("type") == "exception"]
            found = sorted((self._occurrence_from(r, None) for r in rows), key=lambda o: o.original_start)
            return found or None

        return self._cached("modified_occurrences", compute)

    @property
    def deleted_occurrences(self):
        """Deleted occurrences (original starts); None if there are none. No request beyond the blob."""
        from ..recurrence import DeletedOccurrence

        def compute(series):
            return [DeletedOccurrence(start=start) for start in series.deleted_starts()] or None

        return self._cached("deleted_occurrences", compute)

    def _resolve_occurrence(self):
        """Find the Graph id of master.occurrence(index): occurrences and deleted occurrences, in the
        series' order, until the index-th."""
        master_id, index = self._occurrence_of
        master = type(self)(account=self.account, folder=self.folder, id=master_id)
        series = _series.load_series(master)
        if series is None:
            raise ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange(
                f"Item {master_id!r} is not a recurring series master, so it has no occurrence {index}"
            )
        deleted = series.deleted_starts()
        found = []
        low = series.start
        stop = series.end
        while True:
            high = low + _series.WINDOW if stop is None else min(stop, low + _series.WINDOW)
            rows = list(_series.instances(master, low, high))
            found += [
                (EWSDateTime.from_string(r["originalStart"]), r) for r in rows if r.get("originalStart")
            ]
            entries = sorted(found + [(start, None) for start in deleted if start < high], key=lambda e: e[0])
            if len(entries) >= index or (stop is not None and high >= stop) or (stop is None and not rows):
                break
            low = high
        if len(entries) < index:
            raise ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange(
                f"Occurrence index {index} is out of the recurrence range of item {master_id!r} "
                f"({len(entries)} occurrences)"
            )
        start, row = entries[index - 1]
        if row is None:
            raise ErrorCalendarOccurrenceIsDeletedFromRecurrence(
                f"Occurrence {index} of item {master_id!r} (start {start}) was deleted from the series"
            )
        self.id, self.changekey = row["id"], row.get("changeKey")
        self._occurrence_of = None

    # --- meeting responses ----------------------------------------------------------------------
    # Graph: POST /events/{id}/accept, /tentativelyAccept, /decline (attendee) and /cancel
    # (organizer). Graph takes a comment, sendResponse, and for tentativelyAccept and decline a
    # proposed new time. exchangelib's other AcceptItem fields (recipients, attachments, sensitivity
    # other than Normal) have no Graph equivalent.

    def accept(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond("accept", message_disposition, kwargs)

    def tentatively_accept(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond("tentativelyAccept", message_disposition, kwargs)

    def decline(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond("decline", message_disposition, kwargs)

    def cancel(self, **kwargs):
        """The organizer cancels the meeting: Graph mails a cancellation to every attendee and moves
        the event to Deleted Items."""
        from ._responses import respond

        return respond(self.account, self._require_event_id("cancel()"), "cancel", SEND_AND_SAVE_COPY, kwargs)

    def _respond(self, action, message_disposition, kwargs):
        from ._responses import respond

        event_id = self._require_event_id(f"{action}()")
        return respond(self.account, event_id, action, message_disposition, kwargs)

    def _require_event_id(self, operation):
        self._require_id(operation)
        return self.id

    # --- not on Graph ---------------------------------------------------------------------------

    def move(self, to_folder):
        raise UnsupportedFeature(
            "CalendarItem.move() is not supported: Microsoft Graph cannot move an event to another calendar.",
            reason="Graph has no move action for events.",
            replacement="create the event in the other calendar (CalendarItem(folder=other).save()) "
            "and delete this one",
        )

    def copy(self, to_folder):
        raise UnsupportedFeature(
            "CalendarItem.copy() is not supported: Microsoft Graph cannot copy an event.",
            reason="Graph has no copy action for events.",
            replacement="create a new CalendarItem with the same fields in the other calendar",
        )

    # --- helpers ------------------------------------------------------------------------------

    def _attendees(self):
        return [a for name in ATTENDEE_FIELDS for a in (getattr(self, name) or [])]

    def _organizes_meeting(self, after_change=True):
        """Would Graph mail attendees about this event: is this mailbox the organizer of a meeting?

        No request when the attendees are loaded and there are none before or after the change.
        """
        after = self._attendees() if after_change else []
        if set(ATTENDEE_FIELDS) <= self._loaded and self._snapshot is not None:
            before = [a for name in ATTENDEE_FIELDS for a in (self._snapshot.get(name) or [])]
            if not before and not after:
                return False
        params = {"$select": "isOrganizer,attendees"}
        data = self._call("GET", self._event_path(), params=params).json or {}
        return bool(data.get("isOrganizer")) and bool(data.get("attendees") or after)

    def _meeting_mail_refusal(self, operation, what, why, replacement):
        return UnsupportedFeature(
            f"CalendarItem.{operation} would send {what}: {why}, and this cannot be turned off. "
            "exchangelib's default (SEND_TO_NONE) sends nothing, so ewsgraph stops before any change.",
            reason=why,
            replacement=replacement,
        )

    def _require_account(self):
        if not self.account:
            raise ValueError("CalendarItem must have an account")

    def _require_id(self, operation):
        self._require_account()
        if not self.id and self._occurrence_of:
            self._resolve_occurrence()
        if not self.id:
            raise ValueError(f"CalendarItem.{operation} needs an item ID (save() it first)")

    def _event_path(self):
        return f"{self.account.mailbox_path}/events/{path_id(self.id)}"

    def _call(self, method, path, *, params=None, json=None, headers=None):
        try:
            return self.account.transport.send(
                GraphRequest(
                    method,
                    path,
                    params=params or {},
                    json=json,
                    headers=headers or {},
                    mailbox=self.account.primary_smtp_address,
                )
            )
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, PERMISSION, self.account) from exc
