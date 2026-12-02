"""Item-side attachment API: `attachments=` kwarg, `attachments` property, attach(), detach().

Stream D4. Message and CalendarItem are declared in items/__init__.py as
    class Message(SendMixin, ActionsMixin, AttachmentsMixin, MimeContentMixin, _Item)
    class CalendarItem(CalendarItemMixin, AttachmentsMixin, _Item)   # _ATTACHMENT_PARENT = "events"
so __init__ and from_graph here call super() cooperatively and pass unknown kwargs through. How an
event's save() orders the event, its attachments and its attendees: items._calendar.

One local list per item holds every attachment object the item knows: queued ones, uploaded ones
and those read from Graph. exchangelib semantics (exchangelib/items/item.py):
- unsaved item: attach() and detach() only change the list; send()/save() carry the attachments.
  A new item sent twice carries its attachments both times, as in exchangelib.
- saved item (id set): attach() creates on the server at once, detach() deletes at once, and the
  first read of `attachments` merges Graph's list (GET .../attachments, metadata only; contents
  load lazily) into the local objects, keeping their identity.

Each attachment is attached, pending or unconfirmed (OWNERSHIP.md "Wave 2 fix pass"; the outcome
rules are in ewsgraph.attachments._upload). A failed attach() keeps the attachment in the list with
its state; send() uploads the pending ones and refuses a draft with an unconfirmed one
(errors.UnconfirmedAttachmentError) until the caller detach()es it (dropped locally, with a warning
that it may exist on the server) or attach()es it again (uploaded again, with a warning that it may
become a duplicate). An item without an id has nothing on the server: every attachment is pending.
"""

from __future__ import annotations

import warnings
from collections.abc import Iterable, Mapping
from typing import Any

from ..attachments import Attachment, FileAttachment, ItemAttachment, attachment_from_graph
from ..attachments import _api as attachments_api
from ..attachments._models import ATTACHED, PENDING, UNCONFIRMED
from ..attachments._upload import check_attachable, prepare, upload_checked
from ..errors import UnconfirmedAttachmentError, UnsupportedFeature

_STATE = "_d4_attachment_state"


def _from_server(entries: Iterable[Any], parent_item: Any) -> list[Attachment]:
    """Graph's attachments in exchangelib's order: the attached items first, then the files.

    exchangelib reads <t:Attachments> kind by kind (exchangelib.fields.AttachmentField.from_xml),
    so `attachments[0]` is the first ItemAttachment even when the server lists a file before it.
    Each kind keeps Graph's order; kinds exchangelib does not read (ReferenceAttachment) go last.
    Checked against EWS on a tenant 13.11.2026: a message with a file, then a message, inside.
    """
    found = [attachment_from_graph(entry, parent_item=parent_item) for entry in entries]
    rank = {ItemAttachment: 0, FileAttachment: 1}
    return sorted(found, key=lambda att: rank.get(type(att), 2))


class _AttachmentState:
    __slots__ = ("items", "loaded_for", "unreadable")

    def __init__(self) -> None:
        self.items: list[Attachment] = []
        self.loaded_for: str | None = None  # item id whose Graph list has been merged
        # (message, reason, replacement) of an attached item whose attachments Graph did not send
        self.unreadable: tuple[str, str, str | None] | None = None


def _flatten(values: Iterable[Any]) -> list[Attachment]:
    """attach(a), attach(a, b), attach([a, b]) -> [a, b]. TypeError for anything else."""
    result: list[Attachment] = []
    for value in values:
        if isinstance(value, Attachment):
            result.append(value)
            continue
        if value is None or isinstance(value, (str, bytes, bytearray, Mapping)):
            raise TypeError(f"Expected an attachment or a list of attachments, not {type(value).__name__}")
        try:
            members = list(value)
        except TypeError:
            raise TypeError(
                f"Expected an attachment or a list of attachments, not {type(value).__name__}"
            ) from None
        for member in members:
            if not isinstance(member, Attachment):
                raise TypeError(f"Expected an attachment, not {type(member).__name__}")
            result.append(member)
    return result


def _index(items: list[Attachment], att: Attachment) -> int:
    for position, candidate in enumerate(items):
        if candidate is att:
            return position
    return -1


class AttachmentsMixin:
    _ATTACHMENT_PARENT = "messages"  # Graph collection under the mailbox ("events" for a CalendarItem)
    # fields the item reads itself on first access: only() takes them, $select gets these properties
    _READ_ON_ACCESS = {"attachments": ("hasAttachments",)}

    def __init__(self, *args: Any, attachments: Any = None, **kwargs: Any):
        super().__init__(*args, **kwargs)
        self._attachment_state()
        if attachments:
            self.attach(attachments)  # exchangelib: uploads at once if the item already has an id

    @classmethod
    def from_graph(cls, data: Any, **kwargs: Any) -> Any:
        """Also reads an expanded `attachments` array ($expand=attachments) if Graph sent one."""
        item = super().from_graph(data, **kwargs)
        raw = data.get("attachments") if isinstance(data, Mapping) else None
        if isinstance(raw, list):
            state = item._attachment_state()
            state.items[:] = _from_server(raw, item)
            state.loaded_for = item.id
        return item

    # --- state ----------------------------------------------------------------------------------

    def _attachment_state(self) -> _AttachmentState:
        state = self.__dict__.get(_STATE)
        if state is None:
            state = self.__dict__[_STATE] = _AttachmentState()
        return state

    def _register_attachment(self, att: Attachment) -> None:
        """Called by attachments.upload() for every attachment it is given; one entry per object."""
        items = self._attachment_state().items
        if _index(items, att) < 0:
            items.append(att)

    def _state_of(self, att: Attachment) -> str:
        """ATTACHED, PENDING or UNCONFIRMED on this item. Without an id nothing is on the server."""
        if not self.id or att.parent_item is not self:
            return PENDING
        return att._state

    def _on_server(self, att: Attachment) -> bool:
        """Created on this saved item: Graph confirmed it (its id, or inline in the saving request)."""
        return self._state_of(att) == ATTACHED

    def _adopt(self, att: Attachment) -> Attachment:
        """Make `att` this item's: claim an orphan, or copy one that belongs to another item."""
        if att.parent_item is None:
            att.parent_item = self
            att._state, att._ambiguous = PENDING, False  # an orphan is on no item
            return att
        if att.parent_item is self:
            return att
        # exchangelib lets a new item carry another item's attachment; here it becomes a copy so
        # the original keeps its parent and id. Downloads the content if it is not loaded yet.
        return att._copy_for(self)

    def _load_attachments(self, *, force: bool = False) -> None:
        state = self._attachment_state()
        item_id = self.id
        if not item_id or (state.loaded_for == item_id and not force):
            return
        if self.account is None:
            raise ValueError(f"{type(self).__name__} must have an account to read its attachments")
        server = _from_server(attachments_api.list_raw(self), self)
        state.items[:] = self._merge(state.items, server)
        state.loaded_for = item_id

    def _merge(self, local: list[Attachment], server: list[Attachment]) -> list[Attachment]:
        """The server's list in _from_server's order, with known local objects in place of the fresh ones.

        A local object matches by attachment id, or, if it went inline with the request that
        created the item (no id known), by type and name in order. Pending and unconfirmed ones
        stay at the end: an unconfirmed one is never matched to a Graph entry (that would resolve it
        on a guess). Local attached objects Graph does not list any more are dropped.
        """
        by_id = {str(att.attachment_id): att for att in local if self._on_server(att) and att.attachment_id}
        unresolved = [att for att in local if self._on_server(att) and att.attachment_id is None]
        queued = [att for att in local if not self._on_server(att)]
        result: list[Attachment] = []
        for fresh in server:
            mine = by_id.pop(str(fresh.attachment_id), None) if fresh.attachment_id else None
            if mine is None:
                for position, candidate in enumerate(unresolved):
                    if type(candidate) is type(fresh) and candidate.name == fresh.name:
                        mine = unresolved.pop(position)
                        mine.attachment_id = fresh.attachment_id
                        break
            if mine is None:
                result.append(fresh)
                continue
            mine.size = fresh.size
            mine.last_modified_time = fresh.last_modified_time
            if mine.content_type is None:
                mine.content_type = fresh.content_type
            mine.graph_type = fresh.graph_type
            result.append(mine)
        return result + queued

    # --- exchangelib API ------------------------------------------------------------------------

    @property
    def attachments(self) -> list[Attachment]:
        """The item's FileAttachment / ItemAttachment objects (exchangelib: item.attachments).

        Saved item: the first access sends GET .../attachments (metadata only), later ones reuse
        it until the item's id changes. Appending to the list queues an attachment for the next
        send()/save(), as in exchangelib; attach() also creates it at once on a saved item.
        """
        state = self._attachment_state()
        if state.unreadable is not None:
            message, reason, replacement = state.unreadable
            raise UnsupportedFeature(message, reason=reason, replacement=replacement)
        self._load_attachments()
        return state.items

    @attachments.setter
    def attachments(self, value: Any) -> None:
        new = _flatten([value]) if value is not None else []
        current = list(self.attachments)
        removed = [att for att in current if _index(new, att) < 0]
        added = [att for att in new if _index(current, att) < 0]
        if removed:
            self.detach(removed)
        if added:
            self.attach(added)

    def attach(self, *atts: Any, attachments: Any = None) -> None:
        """Add attachments: attach(a), attach(a, b) or attach([a, b]) (exchangelib: one or a list).

        Unsaved item: queued for send()/save(). Saved item: created on the server now (POST or
        upload session), every attachment validated before the first request. If one fails, all
        stay in `attachments`: the failing one pending or unconfirmed, those after it in the state
        they had (an unconfirmed one not attempted stays unconfirmed), and the error is raised. An
        unconfirmed one is uploaded again after a warning (possible duplicate).
        """
        if attachments is not None:
            atts = (*atts, attachments)
        new = _flatten(atts)
        for att in new:
            check_attachable(att)  # wrong types and kinds Graph cannot create, before any request
        if not self.id:
            for att in [self._adopt(att) for att in new]:
                self._register_attachment(att)
            return
        if self.account is None:
            raise ValueError(f"{type(self).__name__} must have an account")
        orphans = [att for att in new if att.parent_item is None]
        adopted = [self._adopt(att) for att in new]
        to_create = [att for att in adopted if self._state_of(att) != ATTACHED]
        try:
            checked = prepare(self, to_create)  # every check before the first request
        except BaseException:
            for att in orphans:
                att.parent_item = None  # nothing changed
            raise
        for att in adopted:
            self._register_attachment(att)
        upload_checked(self, checked)

    def detach(self, attachments: Any) -> None:
        """Remove one attachment or a list (exchangelib). Saved item: DELETE on the server now.

        Pending ones are only dropped locally. An unconfirmed one is dropped locally with a warning
        that it may exist on the server; the next read of `attachments` lists what Graph has.
        """
        targets = _flatten([attachments])
        for att in targets:
            if att.parent_item is not self:
                raise ValueError("Attachment does not belong to this item")
        state = self._attachment_state()
        for att in targets:
            current = self._state_of(att)
            if current == ATTACHED:
                if att.attachment_id is None:
                    self._load_attachments(force=True)  # went inline with the draft: learn its id
                if att.attachment_id is not None:
                    attachments_api.delete(self, att.attachment_id)
            elif current == UNCONFIRMED:
                warnings.warn(
                    f"Attachment {att.name!r} was removed from item {self.id} locally only: its upload "
                    "had no definite outcome, so it may still exist on the server. The next read of "
                    "item.attachments lists what the server has.",
                    UserWarning,
                    stacklevel=2,
                )
                state.loaded_for = None  # re-list on the next read
            position = _index(state.items, att)
            if position >= 0:
                del state.items[position]
            att.parent_item = None
            att.attachment_id = None
            att._state, att._ambiguous = PENDING, False

    # --- for send() (stream D2; OWNERSHIP.md "Wave 2 fix pass") -----------------------------------

    def _attachments_to_send(self) -> list:
        """The pending attachments send()/save() must carry now. Non-destructive: they stay pending.

        Raises errors.UnconfirmedAttachmentError if any attachment is unconfirmed, and (before any
        change) UnsupportedFeature for attachments that cannot be sent. Unsaved item: all of them,
        every time (exchangelib re-sends them too): states and ids left from an earlier message of
        this object (a sent draft, a deleted one) are reset, since nothing of a new message is on
        the server yet.
        """
        state = self._attachment_state()
        if not self.id:
            for att in state.items:
                check_attachable(att)
            for att in state.items:
                if att.parent_item is self:
                    _reset_for_new_message(att)
        unconfirmed = [att for att in state.items if self._state_of(att) == UNCONFIRMED]
        if unconfirmed:
            raise UnconfirmedAttachmentError(tuple(str(att.name) for att in unconfirmed), self.id)
        return self._pending_attachments()

    def _upload_pending_attachments(self) -> None:
        """Upload every pending attachment of this saved item, in order, recording each outcome.

        Every one is validated before the first request. The first failure stops it and is
        re-raised after it is recorded; the ones after it stay pending. Unconfirmed ones are left
        alone (_attachments_to_send() refuses them).
        """
        if not self.id:
            raise ValueError(f"{type(self).__name__} has no id: save it before uploading its attachments")
        pending = self._pending_attachments()
        if pending:
            upload_checked(self, prepare(self, pending))

    def _mark_attachments_sent_inline(self, attachments: Iterable[Attachment]) -> None:
        """After a 2xx sendMail / POST messages that carried `attachments` inline: they are attached."""
        for att in attachments:
            if att.parent_item is None:
                att.parent_item = self
            if att.parent_item is self:
                self._register_attachment(att)
                att._state, att._ambiguous = ATTACHED, False

    def _pending_attachments(self) -> list:
        """Pending attachments in list order, foreign ones replaced by copies. Checks all first."""
        state = self._attachment_state()
        positions = [pos for pos, att in enumerate(state.items) if self._state_of(att) == PENDING]
        for pos in positions:
            check_attachable(state.items[pos])
        pending = []
        for pos in positions:
            att = self._adopt(state.items[pos])
            state.items[pos] = att
            pending.append(att)
        return pending


def _reset_for_new_message(att: Attachment) -> None:
    att._state, att._ambiguous = PENDING, False
    local = getattr(att, "_content", None) is not None and not att._pending_details
    local = local or getattr(att, "_item", None) is not None  # an ItemAttachment's item is local
    if att.attachment_id is not None and local:
        att.attachment_id = None  # belonged to an earlier message of this object
