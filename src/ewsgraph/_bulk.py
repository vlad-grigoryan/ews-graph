"""Account.bulk_*() and Account.fetch() on Graph's JSON batching (POST /$batch).

What these rely on (checked on a tenant 14.11.2026):
- one $batch takes 20 requests at most (21: HTTP 400 "Number of requests inside batch exceed the
  limit"); 20 requests on one mailbox ran without a single 429 (create, read, move, permanentDelete);
- the answers come in any order, each with the id of its request, its own status, headers and body
  (Graph's error JSON for a failure);
- an id has to go to the right collection: GET /events/{message id} and GET /messages/{event id}
  answer 404, and DELETE /messages/{event id} answers 204 while the event stays where it is. So an
  (id, changekey) pair, which does not say what it is, is first looked up as a message, then as an
  event, then as a contact (batched GETs); an Item says what it is.

As in exchangelib, every method returns one result per input, in the input's order, and an error for
one item stands in its place instead of being raised (exchangelib: "a list of either ... or exception
instances"). So does the error of a whole $batch request: it stands for each of its items, and the
next batches still run. Within a batch, a throttled request (429) is sent again after its
Retry-After, and a read also after 502-504; a write that failed with an outcome Graph may have
acted on carries ``outcome_unknown``, as a single write does.

Differences from EWS, each refused in place with UnsupportedFeature: Graph cannot move or copy an
event or a contact, has no soft delete for events and contacts, and sends a draft with a copy in
Sent Items only. bulk_create() and bulk_update() send an item that needs more than one request (an
event or a message with attachments to upload, an event update with Graph's meeting-mail rules)
through its own save(), so those are not batched.
"""

from __future__ import annotations

import time
import uuid
from collections.abc import Callable
from copy import deepcopy
from dataclasses import dataclass, field
from typing import Any
from urllib.parse import quote

from . import errors
from ._ids import path_id
from .constants import (
    ALL_OCCURRENCES,
    AUTO_RESOLVE,
    HARD_DELETE,
    MOVE_TO_DELETED_ITEMS,
    SAVE_ONLY,
    SEND_AND_SAVE_COPY,
    SEND_MEETING_CANCELLATIONS_CHOICES,
    SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES,
    SEND_ONLY,
    SEND_ONLY_TO_ALL,
    SEND_TO_ALL_AND_SAVE_COPY,
    SOFT_DELETE,
)
from .contracts import GraphRequest

BATCH_LIMIT = 20  # Graph's limit of requests in one $batch
MAX_ROUNDS = 4  # re-sends, within one batch, of throttled requests (and of reads after 502-504)
MAX_WAIT = 60.0  # longest single wait for a Retry-After
_sleep = time.sleep  # tests replace it

MESSAGES, EVENTS, CONTACTS = "messages", "events", "contacts"  # Graph collections under the mailbox
READ = {MESSAGES: "Mail.Read", EVENTS: "Calendars.Read", CONTACTS: "Contacts.Read"}
WRITE = {MESSAGES: "Mail.ReadWrite", EVENTS: "Calendars.ReadWrite", CONTACTS: "Contacts.ReadWrite"}
KIND_NAMES = {MESSAGES: "message", EVENTS: "event", CONTACTS: "contact"}
TO_ALL = frozenset({SEND_ONLY_TO_ALL, SEND_TO_ALL_AND_SAVE_COPY})
DELETE_TYPES = (HARD_DELETE, SOFT_DELETE, MOVE_TO_DELETED_ITEMS)
DISPOSITIONS = (SAVE_ONLY, SEND_ONLY, SEND_AND_SAVE_COPY)


def _true(_body: Any) -> bool:
    return True


@dataclass
class Op:
    """One request of a batch; `done` turns its 2xx body into the item's result."""

    method: str
    path: str  # relative to the v1.0 root, query string included
    json: Any = None
    permission: str = "Mail.ReadWrite"
    done: Callable[[Any], Any] = _true
    note: str = ""  # appended to an error Graph may have acted on
    headers: Any = None  # of this request, e.g. Prefer: outlook.body-content-type="text"

    @property
    def reads(self) -> bool:
        return self.method == "GET"


def _with_query(path: str, params: dict[str, str]) -> str:
    if not params:
        return path
    return path + "?" + "&".join(f"{k}={quote(v, safe=',()/:')}" for k, v in params.items())


# --- running a list of requests ---------------------------------------------------------------------


@dataclass
class Ready:
    """A result reached without a batched request (an item saved on its own)."""

    value: Any


def run(account: Any, ops: list[Any], chunk_size: int | None = None) -> list[Any]:
    """Each op's result (or the exception standing for it), in order. An exception or a Ready in
    the list is that item's result already."""
    size = BATCH_LIMIT if not chunk_size else max(1, min(int(chunk_size), BATCH_LIMIT))
    results: list[Any] = [op.value if isinstance(op, Ready) else op if isinstance(op, BaseException) else None
                          for op in ops]
    todo = [n for n, op in enumerate(ops) if isinstance(op, Op)]
    for start in range(0, len(todo), size):
        _run_batch(account, ops, todo[start:start + size], results)
    return results


def _run_batch(account: Any, ops: list[Any], indexes: list[int], results: list[Any]) -> None:
    pending, rounds = list(indexes), 0
    while pending:
        requests = []
        for position, n in enumerate(pending):  # ids are positions in this batch
            op = ops[n]
            entry: dict[str, Any] = {"id": str(position), "method": op.method, "url": op.path}
            if op.json is not None:
                entry["body"] = op.json
                entry["headers"] = {"Content-Type": "application/json"}
            if op.headers:
                entry["headers"] = {**entry.get("headers", {}), **op.headers}
            requests.append(entry)
        reads_only = all(ops[n].reads for n in pending)
        try:
            response = account.transport.send(GraphRequest(
                "POST", "/$batch", json={"requests": requests}, mailbox=account.primary_smtp_address,
                idempotent=True if reads_only else None,
            ))
        except errors.EWSError as exc:  # the whole request failed: its error stands for each item
            for n in pending:
                results[n] = exc
            return
        answers = {str(a.get("id")): a for a in ((response.json or {}).get("responses") or [])}
        again: list[int] = []
        wait = 0.0
        for position, n in enumerate(pending):
            op, answer = ops[n], answers.get(str(position))
            if answer is None:
                error = errors.TransportError("Graph's $batch answer has no response for this request")
                results[n] = error if op.reads else errors.mark_outcome_unknown(error, op.note)
                continue
            status = int(answer.get("status") or 0)
            headers = answer.get("headers") or {}
            if 200 <= status < 300:
                try:
                    results[n] = op.done(answer.get("body"))
                except Exception as exc:  # noqa: BLE001 - a bad answer for one item is that item's error
                    results[n] = exc
                continue
            if status == 429 or (op.reads and status in (502, 503, 504)):
                again.append(n)
                retry_after = errors.parse_retry_after(headers)
                wait = max(wait, min(MAX_WAIT, retry_after if retry_after is not None else 2.0 ** rounds))
                results[n] = errors.from_response(status, headers, answer.get("body"))
                continue
            results[n] = _error(account, op, status, headers, answer.get("body"))
        if not again or rounds >= MAX_ROUNDS:
            for n in again:
                results[n] = errors.RateLimitError(
                    f"{ops[n].method} {ops[n].path.split('?')[0]}: still throttled after {rounds} re-sends "
                    "in $batch", last_error=results[n])
            return
        _sleep(wait)
        pending, rounds = again, rounds + 1


def _error(account: Any, op: Op, status: int, headers: Any, body: Any) -> BaseException:
    error = errors.from_response(status, headers, body)
    if isinstance(error, errors.ErrorAccessDenied):
        from .items._permissions import missing_permission

        return missing_permission(error, op.permission, account)
    if not op.reads and (status == 408 or status >= 500):
        errors.mark_outcome_unknown(error, op.note or f"{op.method} is not idempotent and Graph may "
                                    "already have processed it")
    return error


# --- what the ids are ---------------------------------------------------------------------------


@dataclass
class Target:
    """One input of bulk_delete/move/copy/send/fetch: an Item, or an (id, changekey) pair."""

    kind: str | None
    id: str | None
    changekey: str | None
    item: Any = None
    data: dict[str, Any] = field(default_factory=dict)  # what the lookup GET answered
    error: BaseException | None = None


def kind_of(item: Any) -> str | None:
    from .items import CalendarItem, Contact, Message, _MeetingItem

    if isinstance(item, (Message, _MeetingItem)):
        return MESSAGES
    if isinstance(item, CalendarItem):
        return EVENTS
    if isinstance(item, Contact):
        return CONTACTS
    return None


def targets(ids: Any) -> list[Target]:
    from .properties import ItemId

    if ids is None:
        raise ValueError("'ids' must be an iterable of items or (id, changekey) tuples")
    result = []
    for entry in ids:
        if isinstance(entry, ItemId):
            result.append(Target(None, entry.id, entry.changekey))
        elif isinstance(entry, (tuple, list)) and 1 <= len(entry) <= 2 and isinstance(entry[0], str):
            result.append(Target(None, entry[0], entry[1] if len(entry) > 1 else None))
        elif isinstance(entry, str):
            result.append(Target(None, entry, None))
        elif kind_of(entry) is not None:
            target = Target(kind_of(entry), getattr(entry, "id", None), getattr(entry, "changekey", None),
                            entry)
            if not target.id:
                target.error = ValueError(f"{type(entry).__name__} has no id: save() it first")
            result.append(target)
        else:
            raise ValueError(f"Expected an item or an (id, changekey) tuple, not {entry!r:.80}")
    return result


def _item_path(account: Any, kind: str, item_id: str) -> str:
    return f"{account.mailbox_path}/{kind}/{path_id(item_id)}"


def resolve(account: Any, found: list[Target], chunk_size: int | None,
            select: dict[str, str] | None = None) -> None:
    """Find out what each (id, changekey) pair is: a message, else an event, else a contact."""
    select = select or {MESSAGES: "id", EVENTS: "id,isOrganizer,attendees", CONTACTS: "id"}
    unknown = [t for t in found if t.kind is None and t.error is None]
    for kind in (MESSAGES, EVENTS, CONTACTS):
        if not unknown:
            return
        ops = [Op("GET", _with_query(_item_path(account, kind, t.id), {"$select": select[kind]}),
                  permission=READ[kind], done=lambda body: body) for t in unknown]
        still = []
        for target, result in zip(unknown, run(account, ops, chunk_size), strict=True):
            if isinstance(result, errors.ErrorItemNotFound):
                still.append(target)
            elif isinstance(result, BaseException):
                target.error = result
            else:
                target.kind, target.data = kind, result or {}
        unknown = still
    for target in unknown:
        target.error = errors.ErrorItemNotFound(
            f"No message, event or contact has the id {target.id!r}", status=404, code="ErrorItemNotFound")


def _unsupported(kind: str, what: str, reason: str, replacement: str | None = None) -> Exception:
    return errors.UnsupportedFeature(
        f"{what} is not supported for a {KIND_NAMES[kind]}: {reason}", reason=reason, replacement=replacement)


def _pair(body: Any) -> tuple[str | None, str | None]:
    """A message's (id, changekey) from Graph's answer, in EWS's form (ewsgraph._ids)."""
    from ._ids import to_ews

    body = body or {}
    return to_ews(body.get("id")), to_ews(body.get("changeKey"))


# --- bulk_delete --------------------------------------------------------------------------------


def bulk_delete(account, ids, delete_type=HARD_DELETE, send_meeting_cancellations="SendToNone",
                affected_task_occurrences=ALL_OCCURRENCES, suppress_read_receipts=True, chunk_size=None):
    if delete_type not in DELETE_TYPES:
        raise ValueError(f"delete_type must be one of {DELETE_TYPES}, not {delete_type!r}")
    if send_meeting_cancellations not in SEND_MEETING_CANCELLATIONS_CHOICES:
        raise ValueError(f"Invalid send_meeting_cancellations value {send_meeting_cancellations!r}")
    if affected_task_occurrences != ALL_OCCURRENCES:
        raise errors.UnsupportedFeature(
            "affected_task_occurrences applies to tasks, which ewsgraph does not have",
            replacement="the default ALL_OCCURRENCES")
    found = targets(ids)
    if not found:
        return []
    resolve(account, found, chunk_size)
    if send_meeting_cancellations not in TO_ALL:
        _refuse_meetings(account, found, chunk_size)
    ops: list[Any] = []
    for t in found:
        if t.error is not None:
            ops.append(t.error)
            continue
        path = _item_path(account, t.kind, t.id)
        if t.kind == MESSAGES and delete_type == SOFT_DELETE:
            ops.append(Op("DELETE", path))  # Recoverable Items (checked 11.11.2026)
        elif t.kind == MESSAGES and delete_type == MOVE_TO_DELETED_ITEMS:
            ops.append(Op("POST", path + "/move", {"destinationId": "deleteditems"}))
        elif delete_type == HARD_DELETE:
            ops.append(Op("POST", path + "/permanentDelete", permission=WRITE[t.kind]))
        elif delete_type == MOVE_TO_DELETED_ITEMS:
            ops.append(Op("DELETE", path, permission=WRITE[t.kind]))  # events and contacts: Deleted Items
        else:
            ops.append(_unsupported(t.kind, "delete_type=SOFT_DELETE", "Graph has no soft delete for events "
                                    "and contacts", "HARD_DELETE or MOVE_TO_DELETED_ITEMS"))
    return run(account, ops, chunk_size)


def _refuse_meetings(account: Any, found: list[Target], chunk_size: int | None) -> None:
    """Graph mails cancellations when an organizer deletes a meeting: refuse those in place."""
    from .items._calendar import ATTENDEE_FIELDS

    unknown = []
    for t in found:
        if t.error is not None or t.kind != EVENTS:
            continue
        if "isOrganizer" in t.data:
            continue
        item = t.item
        loaded = item is not None and set(ATTENDEE_FIELDS) <= item._loaded and item._snapshot is not None
        if loaded and not any(item._snapshot.get(name) for name in ATTENDEE_FIELDS):
            continue  # known to have no attendees
        unknown.append(t)
    if unknown:
        ops = [Op("GET", _with_query(_item_path(account, EVENTS, t.id), {"$select": "isOrganizer,attendees"}),
                  permission=READ[EVENTS], done=lambda body: body or {}) for t in unknown]
        for t, result in zip(unknown, run(account, ops, chunk_size), strict=True):
            if isinstance(result, BaseException):
                t.error = result
            else:
                t.data = result
    for t in found:
        if t.error is None and t.kind == EVENTS and t.data.get("isOrganizer") and t.data.get("attendees"):
            t.error = errors.UnsupportedFeature(
                "Deleting this meeting would send cancellations: Graph sends them to every attendee when the "
                "organizer deletes a meeting, and this cannot be turned off. exchangelib's default "
                "(SEND_TO_NONE) sends nothing, so ewsgraph leaves it alone.",
                reason="Graph mails cancellations when the organizer deletes a meeting",
                replacement="bulk_delete(..., send_meeting_cancellations=SEND_TO_ALL_AND_SAVE_COPY)",
            )


# --- bulk_move, bulk_copy, bulk_send ------------------------------------------------------------


def _mail_destination(to_folder: Any) -> str:
    from .folders import BaseFolder
    from .items._actions import _destination

    if isinstance(to_folder, str) or isinstance(to_folder, BaseFolder):
        return _destination(to_folder)
    raise errors.UnsupportedFeature(
        f"Moving or copying items to {to_folder!r:.60} is not supported: Graph moves and copies messages "
        "between mail folders only.",
        replacement="a mail folder, such as account.inbox or account.inbox / 'Name'",
    )


def _transfer(account, ids, to_folder, action, chunk_size):
    destination = _mail_destination(to_folder)
    found = targets(ids)
    if not found:
        return []
    resolve(account, found, chunk_size)
    ops: list[Any] = []
    for t in found:
        if t.error is not None:
            ops.append(t.error)
        elif t.kind != MESSAGES:
            ops.append(_unsupported(t.kind, f"bulk_{action}()", f"Graph has no {action} action for it",
                                    "create it again in the other folder"))
        else:
            ops.append(Op("POST", _item_path(account, MESSAGES, t.id) + f"/{action}",
                          {"destinationId": destination}, done=_pair))
    return run(account, ops, chunk_size)


def bulk_move(account, ids, to_folder, chunk_size=None):
    return _transfer(account, ids, to_folder, "move", chunk_size)


def bulk_copy(account, ids, to_folder, chunk_size=None):
    return _transfer(account, ids, to_folder, "copy", chunk_size)


def bulk_send(account, ids, save_copy=True, copy_to_folder=None, chunk_size=None):
    if copy_to_folder and not save_copy:
        raise AttributeError("'save_copy' must be True when 'copy_to_folder' is set")
    if not save_copy:
        raise errors.UnsupportedFeature("Graph sends saved drafts with a copy in Sent Items",
                                        replacement="bulk_send(ids) (save_copy=True)")
    if copy_to_folder is not None and _mail_destination(copy_to_folder).lower() != "sentitems":
        raise errors.UnsupportedFeature("Graph can only save sent copies in Sent Items",
                                        replacement="copy_to_folder=None (Sent Items)")
    found = targets(ids)
    if not found:
        return []
    resolve(account, found, chunk_size)
    ops: list[Any] = []
    for t in found:
        if t.error is not None:
            ops.append(t.error)
        elif t.kind != MESSAGES:
            ops.append(_unsupported(t.kind, "bulk_send()", "only drafts are sent"))
        else:
            ops.append(Op("POST", _item_path(account, MESSAGES, t.id) + "/send", permission="Mail.Send",
                          note="The draft may have been sent; check Sent Items before sending it again."))
    return run(account, ops, chunk_size)


# --- bulk_update --------------------------------------------------------------------------------


def bulk_update(account, items, conflict_resolution=AUTO_RESOLVE, message_disposition=SAVE_ONLY,
                send_meeting_invitations_or_cancellations="SendToNone", suppress_read_receipts=True,
                chunk_size=None):
    from .items import CalendarItem
    from .query import QuerySet

    if isinstance(items, QuerySet):
        raise ValueError("Cannot bulk update on a queryset")
    if conflict_resolution != AUTO_RESOLVE:
        raise errors.UnsupportedFeature("Graph always applies the change (exchangelib's AUTO_RESOLVE)",
                                        replacement="the default conflict_resolution=AUTO_RESOLVE")
    if message_disposition != SAVE_ONLY:
        raise errors.UnsupportedFeature(
            f"bulk_update(message_disposition={message_disposition!r}) is not supported",
            replacement="bulk_update(...), then bulk_send(...) for the drafts")
    if send_meeting_invitations_or_cancellations not in SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES:
        raise ValueError(f"Invalid send_meeting_invitations_or_cancellations value "
                         f"{send_meeting_invitations_or_cancellations!r}")
    ops: list[Any] = []
    for entry in items:
        try:
            item, names = entry
        except (TypeError, ValueError):
            ops.append(ValueError(f"Expected an (item, fieldnames) tuple, not {entry!r:.80}"))
            continue
        kind = kind_of(item)
        names = list(names or [])
        if kind is None:
            ops.append(ValueError(f"Expected an item, not {item!r:.80}"))
        elif not getattr(item, "id", None):
            ops.append(ValueError(f"{type(item).__name__} has no id: save() it first"))
        elif not names:
            ops.append(ValueError("'fieldnames' must not be empty"))
        elif isinstance(item, CalendarItem):
            ops.append(_saved_alone(item, names, send_meeting_invitations_or_cancellations))
        else:
            try:
                body = item.to_graph(names)
            except Exception as exc:  # noqa: BLE001 - a bad field of one item is that item's error
                ops.append(exc)
                continue
            ops.append(Op("PATCH", _item_path(account, kind, item.id), body, permission=WRITE[kind],
                          done=_updated(item, names)))
    return run(account, ops, chunk_size)


def _saved_alone(item: Any, names: list[str], send: str) -> Any:
    """An event's update goes through its own save(): Graph's meeting-mail rules, pending attachments."""
    try:
        item.save(update_fields=names, send_meeting_invitations=send)
    except Exception as exc:  # noqa: BLE001
        return exc
    return Ready((item.id, item.changekey))


def _updated(item: Any, names: list[str]) -> Callable[[Any], Any]:
    """After the PATCH: the item's new changekey, and these fields count as saved (save() skips them)."""

    def done(body: Any) -> Any:
        item.changekey = (body or {}).get("changeKey", item.changekey)
        if callable(getattr(item, "_remember", None)):  # Contact
            item._remember(names)
        elif isinstance(getattr(item, "_send_snapshot", None), dict):  # Message and meeting messages
            for name in names:
                item._send_snapshot[name] = deepcopy(getattr(item, name))
        return item.id, item.changekey

    return done


# --- bulk_create --------------------------------------------------------------------------------


def bulk_create(account, folder, items, message_disposition=SAVE_ONLY, send_meeting_invitations="SendToNone",
                chunk_size=None):
    from .query import QuerySet

    if isinstance(items, QuerySet):
        raise ValueError("Cannot bulk create items from a QuerySet")
    if message_disposition not in DISPOSITIONS:
        raise ValueError(f"message_disposition must be one of {DISPOSITIONS}, not {message_disposition!r}")
    if send_meeting_invitations not in SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES:
        raise ValueError(f"Invalid send_meeting_invitations value {send_meeting_invitations!r}")
    ops = [_create_op(account, folder, item, message_disposition, send_meeting_invitations) for item in items]
    return run(account, ops, chunk_size)


def _create_op(account, folder, item, disposition, send):
    from .folders.calendar import CalendarFolder
    from .folders.contacts import ContactsFolder
    from .items import CalendarItem, Contact, Message

    kind = kind_of(item)
    if kind is None:
        return ValueError(f"Expected an item, not {item!r:.80}")
    if getattr(item, "id", None):
        return ValueError(f"{type(item).__name__} already has an id: bulk_create() makes new items")
    if item.account is None:
        item.account = account  # exchangelib's CreateItem runs on the account it is given
    try:
        if isinstance(item, Message):
            return _create_message(account, folder, item, disposition)
        if isinstance(item, CalendarItem):
            target = folder if isinstance(folder, CalendarFolder) else None
            if target is None:
                return _unsupported(EVENTS, f"Creating it in {folder}", "Graph keeps events in calendars",
                                    "account.calendar or another Calendar")
            return _create_event(account, target, item, send)
        if isinstance(item, Contact):
            if not isinstance(folder, ContactsFolder):
                return _unsupported(CONTACTS, f"Creating it in {folder}", "Graph keeps contacts in contact "
                                    "folders", "account.contacts or one of its subfolders")
            if not item.display_name:
                return ValueError("'display_name' is a required field with no default")
            return Op("POST", folder.contacts_path, item.to_graph(), permission=WRITE[CONTACTS],
                      done=_new(account, folder, Contact), note=_created_note("contact", folder))
        return _unsupported(MESSAGES, "bulk_create()", "Graph creates a meeting message only by sending the "
                            "meeting")
    except Exception as exc:  # noqa: BLE001 - a bad field of one item is that item's error
        return exc


def _create_message(account, folder, item, disposition):
    from .folders import BaseFolder
    from .items import Message

    if item._attachment_state().items:  # attachments: drafts and uploads, as save() and send() do them
        return _created_alone(item, folder, disposition)
    body = item.to_graph()
    if disposition == SAVE_ONLY:
        if not isinstance(folder, BaseFolder):
            return _unsupported(MESSAGES, f"Saving it in {folder}", "Graph keeps messages in mail folders",
                                "a mail folder, such as account.drafts")
        return Op("POST", folder.collection_path, body, done=_new(account, folder, Message),
                  note=_created_note("draft", folder))
    save_copy = disposition == SEND_AND_SAVE_COPY
    if save_copy and folder is not None and getattr(folder, "folder_id", "").lower() != "sentitems":
        return _unsupported(MESSAGES, "Saving the sent copy outside Sent Items", "Graph saves sent copies in "
                            "Sent Items only", "folder=account.sent")
    return Op("POST", f"{account.mailbox_path}/sendMail", {"message": body, "saveToSentItems": save_copy},
              permission="Mail.Send", note="The message may have been sent; check Sent Items before sending "
              "it again.")


def _create_event(account, folder, item, send):
    from .items import CalendarItem
    from .items._calendar import TO_ALL as EVENT_TO_ALL

    refusal = item._uid_refusal()
    if refusal is not None:
        return refusal
    if item._attachment_state().items:  # created, then attachments, then attendees: save() does it
        return _created_alone(item, folder, None, send)
    if item.start is None or item.end is None:
        return ValueError("A CalendarItem needs 'start' and 'end' to be saved")
    if item._attendees() and send not in EVENT_TO_ALL:
        return errors.UnsupportedFeature(
            "Creating this meeting would send invitations: Graph sends them to every attendee when it "
            "creates an event with attendees, and this cannot be turned off.",
            reason="Graph mails invitations when it creates an event with attendees",
            replacement="bulk_create(..., send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)",
        )
    body = item.to_graph()
    body["transactionId"] = str(uuid.uuid4())
    return Op("POST", folder.events_path, body, permission=WRITE[EVENTS],
              done=_new(account, folder, CalendarItem), note=_created_note("event", folder))


def _created_alone(item, folder, disposition, send=None):
    """An item that takes several requests goes through its own save() / send() (not batched)."""
    from .items import CalendarItem

    item.folder = folder
    try:
        if isinstance(item, CalendarItem):
            item.save(send_meeting_invitations=send)
        elif disposition == SAVE_ONLY:
            item.save()
        else:
            item.send(save_copy=disposition == SEND_AND_SAVE_COPY)
            return Ready(True)
    except Exception as exc:  # noqa: BLE001
        return exc
    return Ready(type(item)(account=item.account, folder=folder, id=item.id, changekey=item.changekey))


def _new(account, folder, cls):
    def done(body):
        item_id, changekey = _pair(body)
        if not item_id:
            lost = errors.TransportError("Graph returned no id for the created item")
            raise errors.mark_outcome_unknown(lost)
        return cls(account=account, folder=folder, id=item_id, changekey=changekey)

    return done


def _created_note(what: str, folder: Any) -> str:
    return f"The {what} may have been created in {folder}; look for it there before creating it again."


# --- fetch --------------------------------------------------------------------------------------


def fetch(account, ids, folder=None, only_fields=None, chunk_size=None):
    """The items with these ids, in order; an error stands in place of one that cannot be read."""
    from .items import CalendarItem, Contact, Message

    models = {MESSAGES: Message, EVENTS: CalendarItem, CONTACTS: Contact}
    found = targets(ids)
    selects: dict[str, str | BaseException] = {}
    for kind, model in models.items():
        try:
            selects[kind] = ",".join(_select(model, only_fields))
        except Exception as exc:  # noqa: BLE001 - a field one kind does not have
            selects[kind] = exc
    results: list[Any] = [None] * len(found)
    unknown = []
    ops: list[Any] = []
    places = []
    for n, t in enumerate(found):
        if t.error is not None:
            results[n] = t.error
        elif t.kind is None:
            unknown.append(n)
        else:
            places.append(n)
            ops.append(_fetch_op(account, t, t.kind, selects[t.kind], models[t.kind], only_fields))
    for n, result in zip(places, run(account, ops, chunk_size), strict=True):
        results[n] = result
    for kind in (MESSAGES, EVENTS, CONTACTS):  # pairs: a message, else an event, else a contact
        if not unknown:
            break
        ops = [_fetch_op(account, found[n], kind, selects[kind], models[kind], only_fields) for n in unknown]
        still = []
        for n, result in zip(unknown, run(account, ops, chunk_size), strict=True):
            if isinstance(result, errors.ErrorItemNotFound):
                still.append(n)
            else:
                results[n] = result
        unknown = still
    for n in unknown:
        results[n] = errors.ErrorItemNotFound(
            f"No message, event or contact has the id {found[n].id!r}", status=404, code="ErrorItemNotFound")
    yield from results


def _select(model: Any, only_fields: Any) -> tuple[str, ...]:
    from .query import CHANGE_KEY, _graph_properties

    if only_fields is None:
        return model.default_select()
    names = [str(name) for name in only_fields]
    props = (prop for name in names for prop in _graph_properties(model, name))
    return (*dict.fromkeys(props), CHANGE_KEY)


def _fetch_op(account, target, kind, select, model, only_fields=None):
    if isinstance(select, BaseException):
        return select
    params = {"$select": select}
    expand = model.expand_param(None if only_fields is None else set(only_fields))
    if expand:
        params["$expand"] = expand
    path = _with_query(_item_path(account, kind, target.id), params)

    def done(body):
        return model.from_graph(body or {}, account=account, folder=None)

    return Op("GET", path, permission=READ[kind], done=done)


def refused(name: str, reason: str, replacement: str | None = None):
    from ._planned import LATER, refusal

    def method(*args: Any, **kwargs: Any) -> Any:
        raise refusal(f"account.{name}()", LATER, reason, replacement)

    method.__name__ = name
    return method
