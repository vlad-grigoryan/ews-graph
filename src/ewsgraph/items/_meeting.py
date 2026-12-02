"""Meeting messages in mail folders: exchangelib's MeetingRequest, MeetingResponse, MeetingCancellation
and MeetingMessage.

Graph lists them with the other messages and marks them with @odata.type (checked on a tenant
11.11.2026, in a plain $select listing):
- #microsoft.graph.eventMessageRequest: a meeting request (exchangelib MeetingRequest);
- #microsoft.graph.eventMessageResponse: an answer to the organizer (MeetingResponse);
- #microsoft.graph.eventMessage: a cancellation (meetingMessageType "meetingCancelled",
  MeetingCancellation), or another meeting notice (MeetingMessage).
EWS returns these as the same four classes, and in exchangelib they are not Message subclasses:
``isinstance(item, Message)`` is False for them, so ewsgraph keeps it that way. They have the
message fields (subject, sender, is_read ...) and the item operations (save, move, delete ...).

MeetingRequest.accept(), tentatively_accept() and decline() answer through the calendar event that
the request belongs to (Graph's eventMessage/event): one GET for its id, then the response. EWS then
moves the request to Deleted Items; Graph leaves it in the Inbox, so ewsgraph moves it (checked on
a tenant 11.11.2026). An answer through the calendar item leaves the request where it is, in EWS and
here.
"""

from __future__ import annotations

import logging

from .._ids import path_id
from ..constants import SEND_AND_SAVE_COPY
from ..errors import ErrorItemNotFound, GraphHTTPError
from ._responses import respond

log = logging.getLogger(__name__)


def meeting_class(data):
    """The exchangelib class for a Graph message row, or None for an ordinary message."""
    from . import MeetingCancellation, MeetingMessage, MeetingRequest, MeetingResponse

    kind = (data.get("@odata.type") or "").removeprefix("#microsoft.graph.")
    if kind == "eventMessageRequest":
        return MeetingRequest
    if kind == "eventMessageResponse":
        return MeetingResponse
    if kind == "eventMessage":
        if data.get("meetingMessageType") in (None, "meetingCancelled"):
            return MeetingCancellation
        return MeetingMessage
    return None


def _get(account, path, params):
    from ..contracts import GraphRequest

    return (
        account.transport.send(
            GraphRequest("GET", path, params=params, mailbox=account.primary_smtp_address)
        ).json
        or {}
    )


def respond_to(account, item_id, action, message_disposition, fields):
    """exchangelib's AcceptItem(reference_item_id=...).send(): the id is a calendar item or a
    meeting request. For a meeting request, as in EWS, the request then goes to Deleted Items."""
    try:
        event_id = _get(
            account, f"{account.mailbox_path}/events/{path_id(item_id)}", {"$select": "id"}
        )["id"]
    except GraphHTTPError as exc:  # a message id is not an event id: 404 or 400
        if exc.status not in (400, 404):
            raise
    else:
        return respond(account, event_id, action, message_disposition, fields)
    result = respond(account, _associated_event(account, item_id), action, message_disposition, fields)
    _to_deleted_items(account, item_id)
    return result


def _to_deleted_items(account, message_id):
    """EWS moves a meeting request to Deleted Items once it is answered; Graph does not."""
    from ..contracts import GraphRequest

    path = f"{account.mailbox_path}/messages/{path_id(message_id)}/move"
    try:
        response = account.transport.send(
            GraphRequest(
                "POST", path, json={"destinationId": "deleteditems"}, mailbox=account.primary_smtp_address
            )
        )
    except GraphHTTPError as exc:
        log.warning(
            "The answer was sent, but the meeting request %s stays in its folder: %s", message_id, exc
        )
        return None
    return (response.json or {}).get("id")


def _associated_event(account, message_id):
    data = _get(
        account,
        f"{account.mailbox_path}/messages/{path_id(message_id)}",
        {"$select": "id", "$expand": "microsoft.graph.eventMessage/event($select=id)"},
    )
    event = data.get("event") or {}
    if not event.get("id"):
        raise ErrorItemNotFound(
            f"Item {message_id!r} has no calendar event to respond to (Graph eventMessage/event is empty)",
            status=404,
        )
    return event["id"]


class MeetingRequestMixin:
    """accept(), tentatively_accept() and decline() on a meeting request."""

    def accept(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond_to_request("accept", message_disposition, kwargs)

    def tentatively_accept(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond_to_request("tentativelyAccept", message_disposition, kwargs)

    def decline(self, message_disposition=SEND_AND_SAVE_COPY, **kwargs):
        return self._respond_to_request("decline", message_disposition, kwargs)

    def _respond_to_request(self, action, message_disposition, kwargs):
        if not self.account or not self.id:
            raise ValueError(f"{type(self).__name__} needs an account and an item ID to respond")
        event_id = _associated_event(self.account, self.id)
        result = respond(self.account, event_id, action, message_disposition, kwargs)
        new_id = _to_deleted_items(self.account, self.id)
        if new_id:
            self.id, self.folder = new_id, self.account.trash
        return result
