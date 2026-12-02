"""Meeting responses: exchangelib's AcceptItem, TentativelyAcceptItem, DeclineItem and
CancelCalendarItem, and the accept(), tentatively_accept(), decline() and cancel() methods.

Graph: POST /events/{id}/accept, /tentativelyAccept, /decline (an attendee answers) and /cancel (the
organizer cancels; Graph mails every attendee and moves the event to Deleted Items). Graph takes:
- ``comment``: exchangelib's ``body``, as text. Graph has no HTML comment, so an HTMLBody is refused,
  and Graph refuses a comment on an answer that is not sent, so SAVE_ONLY takes no body;
- ``sendResponse``: SEND_AND_SAVE_COPY and SEND_ONLY send the answer (Graph keeps a copy in Sent
  Items either way). SAVE_ONLY records the answer on the calendar without mailing the organizer.
  EWS would also leave the unsent answer in Drafts; Graph creates no draft;
- ``proposedNewTime``: exchangelib's ``proposed_start`` and ``proposed_end``, for tentativelyAccept and
  decline only, and only with a response that is sent (a Graph rule).
exchangelib's other AcceptItem fields (recipients, attachments, read receipts, a sensitivity other
than Normal) have no Graph equivalent and are refused before any request.

Like exchangelib's send() for a response that is sent, these return True.

Declining moves the event to Deleted Items, in EWS and Graph alike. Graph lists only messages in
mail folders, so ewsgraph's account.trash does not show that event (exchangelib's does).
"""

from __future__ import annotations

from .._ids import path_id
from ..constants import SAVE_ONLY, SEND_AND_SAVE_COPY, SEND_ONLY
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, UnsupportedFeature
from ..fields import HTMLBody
from ._permissions import missing_permission

MESSAGE_DISPOSITIONS = (SAVE_ONLY, SEND_ONLY, SEND_AND_SAVE_COPY)
_PROPOSING = ("tentativelyAccept", "decline")
_NAMES = {
    "accept": "accept()",
    "tentativelyAccept": "tentatively_accept()",
    "decline": "decline()",
    "cancel": "cancel()",
}


def respond(account, event_id, action, message_disposition, fields):
    """POST /events/{id}/{action}. Every check runs before the request."""
    name = _NAMES[action]
    if message_disposition not in MESSAGE_DISPOSITIONS:
        raise ValueError(
            f"'message_disposition' {message_disposition!r} must be one of {MESSAGE_DISPOSITIONS}"
        )
    fields = dict(fields)
    fields.pop("folder", None)  # where EWS saves a SAVE_ONLY answer; Graph saves no draft
    body = fields.pop("body", None)
    start, end = fields.pop("proposed_start", None), fields.pop("proposed_end", None)
    sensitivity = fields.pop("sensitivity", None)
    if sensitivity not in (None, "Normal"):
        fields["sensitivity"] = sensitivity
    if fields:
        raise UnsupportedFeature(
            f"{name} with {', '.join(sorted(fields))} is not supported: Graph's meeting responses take a "
            "comment (body) and, for tentatively_accept and decline, a proposed new time.",
            reason="Graph's accept, tentativelyAccept, decline and cancel actions have no other parameters.",
        )
    if isinstance(body, HTMLBody):
        raise UnsupportedFeature(
            f"{name} with an HTMLBody is not supported: Graph sends the response comment as plain text.",
            reason="Graph's comment parameter is plain text.",
            replacement="body=Body('...')",
        )
    payload = {"comment": str(body)} if body else {}
    if body and message_disposition == SAVE_ONLY:
        raise UnsupportedFeature(
            f"{name} with SAVE_ONLY and a body is not supported: Graph saves no draft of the answer, and "
            "it takes a comment only with an answer that is sent.",
            reason="Graph refuses a comment when sendResponse is false (checked 11.11.2026).",
            replacement=f"{name[:-2]}(message_disposition=SAVE_ONLY) without a body, or the default "
            "SEND_AND_SAVE_COPY",
        )
    if action == "cancel":
        if message_disposition == SAVE_ONLY:
            raise UnsupportedFeature(
                "cancel() with SAVE_ONLY is not supported: Graph cancels a meeting only by mailing the "
                "cancellation.",
                reason="Graph's cancel action always sends the cancellation to the attendees.",
                replacement="cancel(), or delete the event",
            )
    else:
        payload["sendResponse"] = message_disposition != SAVE_ONLY
    if start is not None or end is not None:
        if action not in _PROPOSING:
            raise UnsupportedFeature(
                f"{name} with a proposed time is not supported: Graph takes a new time with "
                "tentatively_accept() and decline() only.",
                reason="Graph's accept and cancel actions have no proposedNewTime.",
            )
        if start is None or end is None:
            raise ValueError("A proposed new time needs both 'proposed_start' and 'proposed_end'")
        if message_disposition == SAVE_ONLY:
            raise ValueError(
                "Graph sends a proposed new time only with a response that is sent, not SAVE_ONLY"
            )
        from . import CalendarItem

        payload["proposedNewTime"] = {
            "start": CalendarItem.get_field("start").to_graph(start)["start"],
            "end": CalendarItem.get_field("end").to_graph(end)["end"],
        }
    path = f"{account.mailbox_path}/events/{path_id(event_id)}/{action}"
    try:
        account.transport.send(GraphRequest("POST", path, json=payload, mailbox=account.primary_smtp_address))
    except ErrorAccessDenied as exc:
        raise missing_permission(exc, "Calendars.ReadWrite", account) from exc
    return True


def _reference(value):
    from ._actions import _reference as reference

    return reference(value)


class _MeetingReply:
    """exchangelib's BaseMeetingReplyItem: built with account= and reference_item_id= (the calendar
    item or the meeting request), then send()."""

    ACTION = ""

    def __init__(self, account=None, reference_item_id=None, folder=None, **fields):
        if account is None or reference_item_id is None:
            raise ValueError(f"{type(self).__name__} needs account= and reference_item_id=")
        self.account, self.folder = account, folder
        self.reference_item_id = reference_item_id
        self.fields = fields
        for key, value in fields.items():
            setattr(self, key, value)

    def send(self, message_disposition=SEND_AND_SAVE_COPY):
        from ._meeting import respond_to

        item_id, _ = _reference(self.reference_item_id)
        return respond_to(self.account, item_id, self.ACTION, message_disposition, self.fields)


class AcceptItem(_MeetingReply):
    ACTION = "accept"


class TentativelyAcceptItem(_MeetingReply):
    ACTION = "tentativelyAccept"


class DeclineItem(_MeetingReply):
    ACTION = "decline"


class CancelCalendarItem(_MeetingReply):
    ACTION = "cancel"
