"""exchangelib-compatible Account shell. Wave 0, integrator-owned.

Folder properties import ewsgraph.folders lazily, so the folder/item streams never edit this file.
"""

from __future__ import annotations

import warnings
from functools import cached_property
from typing import Any
from urllib.parse import quote

from .auth.identity import Identity  # noqa: F401  (exchangelib.account name)
from .configuration import Configuration
from .constants import DELEGATE, IMPERSONATION
from .contracts import Transport


class Account:
    def __init__(
        self,
        primary_smtp_address: str,
        fullname: str | None = None,
        access_type: str | None = None,
        autodiscover: bool = False,
        credentials: Any = None,
        config: Configuration | None = None,
        locale: str | None = None,
        default_timezone: Any = None,
    ):
        if "@" not in primary_smtp_address:
            raise ValueError(f"primary_smtp_address {primary_smtp_address!r} is not an email address")
        if autodiscover:
            warnings.warn(
                "autodiscover is not needed with Microsoft Graph and is ignored.", stacklevel=2
            )
        access_type = access_type or DELEGATE
        if access_type not in (DELEGATE, IMPERSONATION):
            raise ValueError(f"access_type must be DELEGATE or IMPERSONATION, not {access_type!r}")
        if config is None:
            if credentials is None:
                raise ValueError("Account needs either config or credentials")
            config = Configuration(credentials=credentials)
        self.primary_smtp_address = primary_smtp_address
        self.fullname = fullname
        self.access_type = access_type
        self.config = config
        self.locale = locale
        self.default_timezone = default_timezone  # None means UTC
        from .licensing import check as _check_license

        _check_license(self)  # once per process; warns, never stops (ewsgraph.licensing)

    def __repr__(self) -> str:
        return f"Account({self.primary_smtp_address!r})"

    @property
    def transport(self) -> Transport:
        return self.config.transport

    @property
    def mailbox_path(self) -> str:
        """Both DELEGATE and IMPERSONATION address the mailbox as /users/{smtp}.

        The address is percent-encoded except for '@' and RFC 3986 sub-delimiters, so a '#'
        (guest UPNs such as a_b.com#EXT#@tenant.onmicrosoft.com) or '?' cannot cut the URL short.
        """
        return "/users/" + quote(self.primary_smtp_address, safe="@!$&'()*+,;=")

    def _well_known(self, name: str):
        from .folders import WellKnownFolder

        return WellKnownFolder(self, name)

    @cached_property
    def inbox(self):
        return self._well_known("inbox")

    @cached_property
    def sent(self):
        return self._well_known("sentitems")

    @cached_property
    def drafts(self):
        return self._well_known("drafts")

    @cached_property
    def trash(self):
        return self._well_known("deleteditems")

    @cached_property
    def junk(self):
        return self._well_known("junkemail")

    @cached_property
    def outbox(self):
        return self._well_known("outbox")

    @cached_property
    def calendar(self):
        from .folders.calendar import CalendarFolder

        return CalendarFolder(self)

    @cached_property
    def contacts(self):
        from .folders.contacts import ContactsFolder

        return ContactsFolder(self)

    @cached_property
    def msg_folder_root(self):
        from .folders import RootOfHierarchy

        return RootOfHierarchy(self)

    @cached_property
    def root(self):
        # exchangelib's root is above msg_folder_root; Graph exposes msgfolderroot as the top.
        return self.msg_folder_root

    # --- several items at once (Graph's $batch, ewsgraph._bulk) -----------------------------------

    def bulk_create(self, folder, items, message_disposition="SaveOnly",
                    send_meeting_invitations="SendToNone", chunk_size=None):
        from ._bulk import bulk_create

        return bulk_create(self, folder, items, message_disposition, send_meeting_invitations, chunk_size)

    def bulk_update(self, items, conflict_resolution="AutoResolve", message_disposition="SaveOnly",
                    send_meeting_invitations_or_cancellations="SendToNone", suppress_read_receipts=True,
                    chunk_size=None):
        from ._bulk import bulk_update

        return bulk_update(self, items, conflict_resolution, message_disposition,
                           send_meeting_invitations_or_cancellations, suppress_read_receipts, chunk_size)

    def bulk_delete(self, ids, delete_type="HardDelete", send_meeting_cancellations="SendToNone",
                    affected_task_occurrences="AllOccurrences", suppress_read_receipts=True, chunk_size=None):
        from ._bulk import bulk_delete

        return bulk_delete(self, ids, delete_type, send_meeting_cancellations, affected_task_occurrences,
                           suppress_read_receipts, chunk_size)

    def bulk_send(self, ids, save_copy=True, copy_to_folder=None, chunk_size=None):
        from ._bulk import bulk_send

        return bulk_send(self, ids, save_copy, copy_to_folder, chunk_size)

    def bulk_copy(self, ids, to_folder, chunk_size=None):
        from ._bulk import bulk_copy

        return bulk_copy(self, ids, to_folder, chunk_size)

    def bulk_move(self, ids, to_folder, chunk_size=None):
        from ._bulk import bulk_move

        return bulk_move(self, ids, to_folder, chunk_size)

    def fetch(self, ids, folder=None, only_fields=None, chunk_size=None):
        from ._bulk import fetch

        return fetch(self, ids, folder, only_fields, chunk_size)

    def bulk_archive(self, ids, to_folder, chunk_size=None):
        from ._planned import NEVER, refusal

        raise refusal("account.bulk_archive()", NEVER, "Microsoft Graph has no In-Place Archive API "
                      "(Microsoft promises archive mailbox access for Q4 2026).")

    def bulk_mark_as_junk(self, ids, is_junk, move_item, chunk_size=None):
        from ._planned import LATER, refusal

        raise refusal("account.bulk_mark_as_junk()", LATER,
                      "Graph v1.0 has no markAsJunk action for messages.",
                      "bulk_move(ids, account.junk) moves them to Junk Email (the sender is not blocked)")

    def export(self, items, chunk_size=None):
        from ._planned import LATER, refusal

        raise refusal("account.export()", LATER, "Graph's mailbox import/export API is in preview.",
                      "Message.mime_content for one message")

    def upload(self, data, chunk_size=None):
        from ._planned import LATER, refusal

        raise refusal("account.upload()", LATER, "Graph's mailbox import/export API is in preview.")

    def fetch_personas(self, ids):
        from ._planned import NEVER, refusal

        raise refusal("account.fetch_personas()", NEVER, "Graph has no personas (EWS FindPeople).",
                      "account.contacts.all()")

    # --- exchangelib features ewsgraph does not run yet: explaining errors, not AttributeError ----

    @cached_property
    def protocol(self):
        from ._planned import AccountProtocol

        return AccountProtocol(self)


    # --- inbox rules (Graph's messageRules, ewsgraph.rules) ------------------------------------------

    @property
    def rules(self):
        """The inbox rules, as Rule objects (exchangelib API; read on every access)."""
        from .rules import get_rules

        return get_rules(self)

    def create_rule(self, rule):
        """Create an inbox rule; sets rule.id (exchangelib API)."""
        from .rules import create_rule

        create_rule(self, rule)

    def set_rule(self, rule):
        """Replace an inbox rule with `rule` (exchangelib API: the rule needs its id)."""
        from .rules import set_rule

        set_rule(self, rule)

    def delete_rule(self, rule):
        """Delete an inbox rule; clears rule.id (exchangelib API)."""
        from .rules import delete_rule

        delete_rule(self, rule)

    @cached_property
    def tasks(self):
        """The default Microsoft To Do list, which is EWS's Tasks folder (ewsgraph.folders.tasks)."""
        from .folders.tasks import TasksFolder

        return TasksFolder(self)

    @property
    def oof_settings(self):
        """Automatic replies (Graph's mailboxSettings/automaticRepliesSetting), read on every access as
        in exchangelib. Assigning an OofSettings saves it (PATCH /mailboxSettings)."""
        from .settings import read

        return read(self)

    @oof_settings.setter
    def oof_settings(self, value):
        from .settings import write

        write(self, value)
