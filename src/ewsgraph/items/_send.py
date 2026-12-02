"""Message creation, updates, and delivery through Microsoft Graph.

If an attachment upload fails after draft creation, the draft and its ID are kept,
so a later send can resume after the attachment state is resolved.
"""

from copy import deepcopy

from .._ids import path_id
from ..contracts import GraphRequest
from ..errors import (
    ErrorAccessDenied,
    TransportError,
    UnsupportedFeature,
    mark_outcome_unknown,
)
from ._permissions import missing_permission


class SendMixin:
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._send_snapshot = None

    @classmethod
    def from_graph(cls, data, **kwargs):
        item = super().from_graph(data, **kwargs)
        item._remember_fields()
        return item

    def _remember_fields(self):
        self._send_snapshot = {name: deepcopy(getattr(self, name)) for name in type(self).field_names()}

    def _account(self):
        if not self.account:
            raise ValueError(f"{self.__class__.__name__} must have an account")
        return self.account

    @staticmethod
    def _options(conflict_resolution, send_meeting_invitations):
        if conflict_resolution != "AutoResolve":
            raise UnsupportedFeature("Graph cannot honor this conflict resolution option")
        if send_meeting_invitations != "SendToNone":
            raise UnsupportedFeature("Graph cannot honor meeting invitation options for messages")

    def _request(self, method, path, body, permission):
        account = self._account()
        try:
            return account.transport.send(
                GraphRequest(method, path, json=body, mailbox=account.primary_smtp_address)
            )
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, permission, account) from exc

    @staticmethod
    def _attachment_api(pending):
        if not pending:
            return None
        from .. import attachments

        return attachments

    def _draft_path(self):
        folder_id = self.folder.folder_id if self.folder else "drafts"
        return f"{self._account().mailbox_path}/mailFolders/{path_id(folder_id)}/messages"

    def _item_path(self):
        return f"{self._account().mailbox_path}/messages/{path_id(self.id)}"

    def _create_draft(self, pending):
        api = self._attachment_api(pending)
        upload = bool(api and api.needs_upload(pending))
        body = self.to_graph()
        if pending and not upload:
            body["attachments"] = api.inline_payload(pending)
        folder_id = self.folder.folder_id if self.folder else "drafts"
        note = f"A draft may already exist in folder {folder_id!r}; check that folder before retrying."
        try:
            response = self._request("POST", self._draft_path(), body, "Mail.ReadWrite")
        except TransportError as exc:
            if exc.outcome_unknown:
                mark_outcome_unknown(exc, note)
            raise
        data = response.json or {}
        if not data.get("id"):
            raise mark_outcome_unknown(
                TransportError("Graph did not return an ID for the created draft"), note
            )
        self.id, self.changekey = data["id"], data.get("changeKey")
        self._remember_fields()
        if upload:
            self._upload_pending_attachments()
        elif pending:
            self._mark_attachments_sent_inline(pending)

    def _update_draft(self, update_fields):
        if update_fields:
            names = list(update_fields)
        else:
            names = [
                name
                for name in type(self).field_names()
                if not self.get_field(name).read_only
                and (
                    (self._send_snapshot is None and getattr(self, name) is not None)
                    or (
                        self._send_snapshot is not None
                        and (
                            getattr(self, name) != self._send_snapshot.get(name)
                            or (name == "body" and type(self.body) is not type(self._send_snapshot["body"]))
                        )
                    )
                )
            ]
        body = self.to_graph(names)
        if not body:
            return
        response = self._request("PATCH", self._item_path(), body, "Mail.ReadWrite")
        data = response.json or {}
        self.changekey = data.get("changeKey", self.changekey)
        if self._send_snapshot is None:
            self._send_snapshot = {}
            for name in type(self).field_names():
                self._send_snapshot[name] = None
        for name in names:
            self._send_snapshot[name] = deepcopy(getattr(self, name))

    def save(
        self, update_fields=None, conflict_resolution="AutoResolve", send_meeting_invitations="SendToNone"
    ):
        self._account()
        self._options(conflict_resolution, send_meeting_invitations)
        if self.id:
            self._update_draft(update_fields)
            self._upload_pending_attachments()
        else:
            if update_fields:
                raise ValueError("'update_fields' is only valid for updates")
            self._create_draft(self._attachments_to_send())
        return self

    def _send_existing(self):
        self._attachments_to_send()
        self._upload_pending_attachments()
        self._request("POST", self._item_path() + "/send", None, "Mail.Send")
        self.id = self.changekey = None
        self.folder = self.account.sent

    def send(
        self,
        save_copy=True,
        copy_to_folder=None,
        conflict_resolution="AutoResolve",
        send_meeting_invitations="SendToNone",
    ):
        self._account()
        self._options(conflict_resolution, send_meeting_invitations)
        if copy_to_folder and not save_copy:
            raise AttributeError("'save_copy' must be True when 'copy_to_folder' is set")
        if copy_to_folder and copy_to_folder.folder_id.lower() != "sentitems":
            raise UnsupportedFeature("Graph can only save sent copies in Sent Items")
        if self.id:
            if not save_copy:
                raise UnsupportedFeature("Graph sends saved drafts with a copy in Sent Items")
            self._send_existing()
            return None
        pending = self._attachments_to_send()
        api = self._attachment_api(pending)
        if api and api.needs_upload(pending):
            if not save_copy:
                raise UnsupportedFeature("Graph sends uploaded drafts with a copy in Sent Items")
            self._create_draft([])
            self._send_existing()
            return True
        message = self.to_graph()
        if pending:
            message["attachments"] = api.inline_payload(pending)
        self._request(
            "POST",
            self.account.mailbox_path + "/sendMail",
            {"message": message, "saveToSentItems": save_copy},
            "Mail.Send",
        )
        self._mark_attachments_sent_inline(pending)
        if save_copy:
            self.folder = copy_to_folder or self.account.sent
        return True if save_copy else None

    def send_and_save(
        self, update_fields=None, conflict_resolution="AutoResolve", send_meeting_invitations="SendToNone"
    ):
        self._account()
        self._options(conflict_resolution, send_meeting_invitations)
        if self.id:
            self._update_draft(update_fields)
            self._send_existing()
            return None
        else:
            if self.folder and self.folder.folder_id.lower() != "sentitems":
                raise UnsupportedFeature("Graph can only save sent copies in Sent Items")
            self.send(
                save_copy=True,
                conflict_resolution=conflict_resolution,
                send_meeting_invitations=send_meeting_invitations,
            )
        return True
