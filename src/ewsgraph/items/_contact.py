"""Contact: exchangelib's personal contact on Graph's /contacts (permission Contacts.ReadWrite).

Checked on a tenant 14.11.2026:
- POST /contactFolders/{id}/contacts creates a contact and answers with all of it; PATCH changes the
  properties it is given; null, [] and {} clear a string, a list and an address;
- DELETE moves a contact to Deleted Items (EWS finds it there), which is exchangelib's
  move_to_trash(); POST .../permanentDelete removes it, as exchangelib's delete() (hard delete)
  does. Graph has no soft delete, and no move or copy, for contacts;
- Graph computes displayName when it is not sent; exchangelib requires display_name, so ewsgraph
  does too, before any request.
How the fields map (labels, phones, addresses, birthday, notes): ewsgraph.fields._contacts.
"""

from __future__ import annotations

from copy import deepcopy

from .._ids import path_id
from ..constants import AUTO_RESOLVE, SEND_MEETING_INVITATIONS_AND_CANCELLATIONS_CHOICES
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, TransportError, UnsupportedFeature, mark_outcome_unknown
from ._permissions import missing_permission

READ = "Contacts.Read"
WRITE = "Contacts.ReadWrite"


class ContactMixin:
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._snapshot = None  # field values as last read from or written to Graph

    @classmethod
    def from_graph(cls, data, **kwargs):
        item = super().from_graph(data, **kwargs)
        item._remember()
        return item

    def _field_names(self):
        return type(self).field_names()

    def _remember(self, names=None):
        if self._snapshot is None:
            self._snapshot = {}
        for name in names or self._field_names():
            self._snapshot[name] = deepcopy(getattr(self, name))

    def _changed_names(self):
        changed = []
        for name in self._field_names():
            if self.get_field(name).read_only:
                continue
            value = getattr(self, name)
            if self._snapshot is None:
                if value is not None:
                    changed.append(name)
            elif value != self._snapshot.get(name) or type(value) is not type(self._snapshot.get(name)):
                changed.append(name)
        return changed

    # --- writing ------------------------------------------------------------------------------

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
        if self.id:
            self._update(update_fields)
        else:
            if update_fields:
                raise ValueError("'update_fields' is only valid for updates")
            self._create()
        return self

    def _create(self):
        if not self.display_name:
            raise ValueError("'display_name' is a required field with no default")  # exchangelib's check
        body = self.to_graph()
        folder = self.folder if getattr(self.folder, "contacts_path", None) else self.account.contacts
        note = (
            f"The contact may have been created in {folder}; Graph has no transactionId for contacts, so "
            "look for it there before saving this object again."
        )
        try:
            response = self._call("POST", folder.contacts_path, json=body)
        except TransportError as exc:
            if exc.outcome_unknown:
                mark_outcome_unknown(exc, note)
            raise
        data = response.json or {}
        if not data.get("id"):
            lost = TransportError("Graph did not return an ID for the created contact")
            raise mark_outcome_unknown(lost, note)
        self.id, self.changekey = data["id"], data.get("changeKey")
        self.folder = folder
        self._loaded = frozenset(self._field_names())  # what was written is the whole state
        self._remember()

    def _update(self, update_fields):
        names = list(update_fields) if update_fields else self._changed_names()
        if not names:
            return
        body = self.to_graph(names)
        if not body:
            return
        data = self._call("PATCH", self._contact_path(), json=body).json or {}
        self.changekey = data.get("changeKey", self.changekey)
        self._remember(names)

    def refresh(self):
        """Reload every field from the server (exchangelib's Item.refresh()). Returns self."""
        self._require_id("refresh()")
        params = type(self).read_params()
        data = self._call("GET", self._contact_path(), params=params, permission=READ).json or {}
        fresh = type(self).from_graph(data, account=self.account, folder=self.folder)
        for name in self._field_names():
            setattr(self, name, getattr(fresh, name))
        self.changekey = fresh.changekey or self.changekey
        self._loaded, self._snapshot = fresh._loaded, fresh._snapshot
        return self

    # --- deleting -----------------------------------------------------------------------------

    def delete(self, send_meeting_cancellations="SendToNone", affected_task_occurrences="AllOccurrences",
               suppress_read_receipts=True):
        """exchangelib's hard delete: Graph's permanentDelete."""
        self._require_id("delete()")
        self._call("POST", self._contact_path() + "/permanentDelete")
        self.id = self.changekey = None
        self.folder = None

    def move_to_trash(
        self, send_meeting_cancellations="SendToNone", affected_task_occurrences="AllOccurrences",
        suppress_read_receipts=True,
    ):
        """Graph's DELETE: the contact goes to Deleted Items."""
        self._require_id("move_to_trash()")
        self._call("DELETE", self._contact_path())
        self.id = self.changekey = None
        self.folder = self.account.trash

    def soft_delete(self, send_meeting_cancellations="SendToNone", affected_task_occurrences="AllOccurrences",
                    suppress_read_receipts=True):
        raise UnsupportedFeature(
            "Contact.soft_delete() is not supported: Graph has no soft delete for contacts. DELETE moves a "
            "contact to Deleted Items and permanentDelete removes it.",
            replacement="move_to_trash() or delete()",
        )

    def move(self, to_folder):
        raise UnsupportedFeature(
            "Contact.move() is not supported: Microsoft Graph cannot move a contact to another folder.",
            reason="Graph has no move action for contacts.",
            replacement="create the contact in the other folder (Contact(folder=other, ...).save()) and "
            "delete this one",
        )

    def copy(self, to_folder):
        raise UnsupportedFeature(
            "Contact.copy() is not supported: Microsoft Graph cannot copy a contact.",
            reason="Graph has no copy action for contacts.",
            replacement="create a new Contact with the same fields in the other folder",
        )

    # --- helpers ------------------------------------------------------------------------------

    def _require_account(self):
        if not self.account:
            raise ValueError("Contact must have an account")

    def _require_id(self, operation):
        self._require_account()
        if not self.id:
            raise ValueError(f"Contact.{operation} needs an item ID (save() it first)")

    def _contact_path(self):
        return f"{self.account.mailbox_path}/contacts/{path_id(self.id)}"

    def _call(self, method, path, *, params=None, json=None, permission=WRITE):
        try:
            return self.account.transport.send(
                GraphRequest(method, path, params=params or {}, json=json,
                             mailbox=self.account.primary_smtp_address)
            )
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, permission, self.account) from exc
