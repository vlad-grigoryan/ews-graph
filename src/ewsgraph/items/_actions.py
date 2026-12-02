"""Message actions using Graph's message endpoints.

Subject overrides and HTML replies use a draft: Graph's comment is plain text and
cannot override the generated subject. Creating a draft requires Mail.ReadWrite
in addition to Mail.Send. Draft creation and sending are separate operations.
Reply-all recipient fields start as None because Graph computes recipients server-side;
setting them sends exactly the values set.
"""

from __future__ import annotations

from copy import deepcopy
from html import escape

from .._ids import path_id
from ..contracts import GraphRequest
from ..errors import (
    ErrorAccessDenied,
    GraphHTTPError,
    RateLimitError,
    TransportError,
    UnsupportedFeature,
    mark_outcome_unknown,
)
from ..fields import HTMLBody
from ._permissions import missing_permission


def _send(account, method, path, payload=None, permission="Mail.ReadWrite", params=None):
    try:
        return account.transport.send(
            GraphRequest(
                method,
                path,
                params=params or {},
                json=payload,
                mailbox=account.primary_smtp_address,
            )
        )
    except ErrorAccessDenied as exc:
        raise missing_permission(exc, permission, account) from exc


def _send_definitely_rejected(exc):
    if exc.outcome_unknown:
        return False
    if isinstance(exc, GraphHTTPError):
        return 400 <= exc.status < 500 and exc.status != 408
    if isinstance(exc, RateLimitError):
        last = exc.last_error
        return isinstance(last, GraphHTTPError) and last.status == 429 and not last.outcome_unknown
    return False


def _field_names(item):
    return type(item).field_names()


def _destination(folder):
    value = folder if isinstance(folder, str) else getattr(folder, "folder_id", None)
    if not isinstance(value, str) or not value:
        raise ValueError("to_folder must have a non-empty folder_id")
    return value


class _Reply:
    """Deferred reply object, matching the create_reply family of methods."""

    def __init__(
        self,
        item,
        action,
        subject,
        body,
        to_recipients=None,
        cc_recipients=None,
        bcc_recipients=None,
        author=None,
    ):
        self.account = item.account
        self.reference_item_id = (item.id, item.changekey)
        self.action = action
        self.subject, self.new_body = subject, body
        self.to_recipients, self.cc_recipients = to_recipients, cc_recipients
        self.bcc_recipients, self.author = bcc_recipients, author
        self._initial_recipients = deepcopy(
            {name: getattr(self, name) for name in ("to_recipients", "cc_recipients", "bcc_recipients")}
        )
        self._item = item

    def send(self, save_copy=True, copy_to_folder=None):
        if copy_to_folder and not save_copy:
            raise AttributeError("'save_copy' must be True when 'copy_to_folder' is set")
        if not save_copy or copy_to_folder:
            raise UnsupportedFeature("Reply send options are not supported by Graph actions")
        if not self.account:
            raise ValueError("Reply must have an account")
        if not self.reference_item_id[0]:
            raise ValueError("Reply must have an ID")
        if not isinstance(self.new_body, str):
            raise ValueError("Body must be a string")
        if self.subject is not None and not isinstance(self.subject, str):
            raise ValueError("Subject must be a string or None")
        message = {}
        for name in ("to_recipients", "cc_recipients", "bcc_recipients", "author"):
            value = getattr(self, name)
            changed = name in self._initial_recipients and value != self._initial_recipients[name]
            if value is not None or changed:
                if value is None:
                    value = []
                message.update(self._item.get_field(name).to_graph(value))
        base = f"{self.account.mailbox_path}/messages/{path_id(self.reference_item_id[0])}"
        if self.subject is None and not isinstance(self.new_body, HTMLBody):
            payload = {"comment": str(self.new_body)}
            if message:
                payload["message"] = message
            _send(self.account, "POST", f"{base}/{self.action}", payload, "Mail.Send")
            return None

        create = {"reply": "createReply", "replyAll": "createReplyAll", "forward": "createForward"}
        payload = {} if isinstance(self.new_body, HTMLBody) else {"comment": str(self.new_body)}
        note = "A reply draft may already exist in Drafts; check Drafts before retrying."
        try:
            response = _send(self.account, "POST", f"{base}/{create[self.action]}", payload)
        except TransportError as exc:
            if exc.outcome_unknown:
                mark_outcome_unknown(exc, note)
            raise
        data = response.json or {}
        draft_id = data.get("id")
        if not draft_id:
            raise mark_outcome_unknown(TransportError("Graph did not return a draft ID"), note)
        draft = f"{self.account.mailbox_path}/messages/{path_id(draft_id)}"

        def cleanup():
            try:
                _send(self.account, "DELETE", draft)
            except Exception:
                pass

        if isinstance(self.new_body, HTMLBody):
            original = data.get("body")
            if not isinstance(original, dict) or not isinstance(original.get("content"), str):
                cleanup()
                raise ValueError("Graph did not return the draft body")
            content = original["content"]
            if original.get("contentType", "").lower() != "html":
                content = "<pre>" + escape(content) + "</pre>"
            message["body"] = {"contentType": "html", "content": str(self.new_body) + content}
        if self.subject is not None:
            message["subject"] = self.subject
        if message:
            try:
                _send(self.account, "PATCH", draft, message)
            except Exception:
                cleanup()
                raise
        try:
            _send(self.account, "POST", f"{draft}/send", permission="Mail.Send")
        except TransportError as exc:
            if _send_definitely_rejected(exc):
                cleanup()
            raise
        return None

    def save(self, folder):
        raise UnsupportedFeature("Saving reply objects is not supported in v0.1")


def _reference(value):
    """exchangelib's reference_item_id: a ReferenceItemId/ItemId-like object, an (id, changekey) pair
    or a bare id."""
    if isinstance(value, str):
        return value, None
    if isinstance(value, tuple):
        return (value + (None,))[:2]
    return getattr(value, "id", None), getattr(value, "changekey", None)


class _ReplyKind(_Reply):
    """The exchangelib class names for the three replies. item.create_reply() and the others return
    them. exchangelib-style direct construction works too:
    ReplyToItem(account=a, reference_item_id=ItemId(id, changekey), subject=..., new_body=...)."""

    ACTION = ""

    def __init__(
        self,
        item=None,
        subject=None,
        body=None,
        to_recipients=None,
        cc_recipients=None,
        bcc_recipients=None,
        author=None,
        *,
        account=None,
        reference_item_id=None,
        new_body=None,
        **other,
    ):
        name = type(self).__name__
        if other:
            raise UnsupportedFeature(
                f"{name} fields {sorted(other)} are not supported by ewsgraph v0.1.",
                reason="Graph's reply actions take recipients, subject and body only.",
            )
        if item is None:
            if account is None or reference_item_id is None:
                raise ValueError(f"{name} needs an item, or account and reference_item_id")
            from . import Message

            item_id, changekey = _reference(reference_item_id)
            item = Message(account=account, id=item_id, changekey=changekey)
        if new_body is not None:
            body = new_body
        super().__init__(
            item, self.ACTION, subject, body, to_recipients, cc_recipients, bcc_recipients, author
        )


class ReplyToItem(_ReplyKind):
    ACTION = "reply"


class ReplyAllToItem(_ReplyKind):
    ACTION = "replyAll"


class ForwardItem(_ReplyKind):
    ACTION = "forward"


class ActionsMixin:
    def _require_action(self):
        if not self.account:
            raise ValueError(f"{self.__class__.__name__} must have an account")
        if not self.id:
            raise ValueError(f"{self.__class__.__name__} must have an ID")

    def _action_path(self):
        return f"{self.account.mailbox_path}/messages/{path_id(self.id)}"

    def refresh(self):
        """Reload every field from the server, as exchangelib's Item.refresh() does. Returns self.

        One GET /messages/{id} with the fields a query reads. Every field is replaced, the changekey
        too, and nothing local survives a field the server changed, as in exchangelib. The folder is
        kept (exchangelib's refresh() does not move it either). Attachments are listed again on their
        next read; the attachment objects already known keep their identity (exchangelib makes new ones
        and points them at this item), and pending ones stay queued.
        """
        self._require_action()
        params = type(self).read_params()
        response = _send(self.account, "GET", self._action_path(), permission="Mail.Read", params=params)
        data = response.json or {}
        fresh = type(self).from_graph(data, account=self.account, folder=self.folder)
        for name in _field_names(self):
            setattr(self, name, getattr(fresh, name))
        self.changekey = fresh.changekey or self.changekey
        self._loaded = fresh._loaded
        if callable(getattr(self, "_remember_fields", None)):
            self._remember_fields()  # what save() compares against: the server's values now
        if callable(getattr(self, "_attachment_state", None)):
            self._attachment_state().loaded_for = None
        return self

    def create_reply(
        self, subject, body, to_recipients=None, cc_recipients=None, bcc_recipients=None, author=None
    ):
        self._require_action()
        if not to_recipients:
            if not self.author:
                raise ValueError("'to_recipients' must be set when message has no 'author'")
            to_recipients = [self.author]
        return ReplyToItem(self, subject, body, to_recipients, cc_recipients, bcc_recipients, author)

    def reply(self, subject, body, to_recipients=None, cc_recipients=None, bcc_recipients=None, author=None):
        return self.create_reply(subject, body, to_recipients, cc_recipients, bcc_recipients, author).send()

    def create_reply_all(self, subject, body, author=None):
        """Create a reply whose recipient fields are None until explicitly set.

        Graph computes reply-all recipients server-side. Setting recipient fields sends
        exactly the values set.
        """
        self._require_action()
        return ReplyAllToItem(self, subject, body, author=author)

    def reply_all(self, subject, body, author=None):
        return self.create_reply_all(subject, body, author).send()

    def create_forward(self, subject, body, to_recipients, cc_recipients=None, bcc_recipients=None):
        self._require_action()
        return ForwardItem(self, subject, body, to_recipients, cc_recipients, bcc_recipients)

    def forward(self, subject, body, to_recipients, cc_recipients=None, bcc_recipients=None):
        return self.create_forward(subject, body, to_recipients, cc_recipients, bcc_recipients).send()

    def copy(self, to_folder):
        self._require_action()
        result = (
            _send(
                self.account,
                "POST",
                f"{self._action_path()}/copy",
                {"destinationId": _destination(to_folder)},
            ).json
            or {}
        )
        if not result.get("id"):
            raise ValueError("Graph did not return the copied message ID")
        return result["id"], result.get("changeKey")

    def move(self, to_folder):
        self._require_action()
        result = (
            _send(
                self.account,
                "POST",
                f"{self._action_path()}/move",
                {"destinationId": _destination(to_folder)},
            ).json
            or {}
        )
        if not result.get("id"):
            raise ValueError("Graph did not return the moved message ID")
        self.id, self.changekey, self.folder = result["id"], result.get("changeKey"), to_folder

    def _delete_action(
        self, action, send_meeting_cancellations, affected_task_occurrences, suppress_read_receipts
    ):
        self._require_action()
        if (send_meeting_cancellations, affected_task_occurrences, suppress_read_receipts) != (
            "SendToNone",
            "AllOccurrences",
            True,
        ):
            raise UnsupportedFeature("Non-default deletion options are not supported for Graph messages")
        path = self._action_path()
        if action == "trash":
            _send(self.account, "POST", f"{path}/move", {"destinationId": "deleteditems"})
            folder = self.account.trash
        elif action == "soft":
            _send(self.account, "DELETE", path)
            from ..folders import WellKnownFolder

            folder = WellKnownFolder(self.account, "recoverableitemsdeletions")
        else:
            _send(self.account, "POST", f"{path}/permanentDelete")
            folder = None
        self.id, self.changekey, self.folder = None, None, folder

    def delete(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences="AllOccurrences",
        suppress_read_receipts=True,
    ):
        self._delete_action(
            "hard", send_meeting_cancellations, affected_task_occurrences, suppress_read_receipts
        )

    def soft_delete(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences="AllOccurrences",
        suppress_read_receipts=True,
    ):
        self._delete_action(
            "soft", send_meeting_cancellations, affected_task_occurrences, suppress_read_receipts
        )

    def move_to_trash(
        self,
        send_meeting_cancellations="SendToNone",
        affected_task_occurrences="AllOccurrences",
        suppress_read_receipts=True,
    ):
        self._delete_action(
            "trash", send_meeting_cancellations, affected_task_occurrences, suppress_read_receipts
        )
