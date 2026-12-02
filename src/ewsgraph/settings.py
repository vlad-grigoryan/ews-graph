"""exchangelib's OofSettings (exchangelib.settings) on Graph's mailboxSettings/automaticRepliesSetting.

account.oof_settings reads GET /users/{id}/mailboxSettings/automaticRepliesSetting on every access, as
exchangelib sends GetUserOofSettings on every access; ``account.oof_settings = OofSettings(...)``
sends PATCH /users/{id}/mailboxSettings after the checks exchangelib's clean() makes.

Checked on a tenant 14.11.2026: for the same mailbox Graph and EWS answer the same state, audience
and window (when automatic replies are off, both give a window from today 09:00 to tomorrow 09:00
UTC). Graph sends "" for an empty reply, exchangelib reads None. As in exchangelib, a reply left
None is sent empty, so OofSettings(state=DISABLED) also clears the reply texts.

Graph's names: status disabled / alwaysEnabled / scheduled (exchangelib Disabled / Enabled /
Scheduled), externalAudience none / contactsOnly / all (None / Known / All).
"""

from __future__ import annotations

import datetime as dt
from typing import Any

from . import errors
from .contracts import GraphRequest

__all__ = ["OofSettings"]

STATES = {"disabled": "Disabled", "alwaysEnabled": "Enabled", "scheduled": "Scheduled"}
AUDIENCES = {"none": "None", "contactsOnly": "Known", "all": "All"}
FIELDS = ("state", "external_audience", "start", "end", "internal_reply", "external_reply")


class OofSettings:
    """Automatic replies of a mailbox (exchangelib.settings.OofSettings). Keywords only."""

    ENABLED = "Enabled"
    SCHEDULED = "Scheduled"
    DISABLED = "Disabled"
    STATE_CHOICES = (ENABLED, SCHEDULED, DISABLED)
    EXTERNAL_AUDIENCE_CHOICES = ("None", "Known", "All")

    def __init__(self, *, state=None, external_audience=None, start=None, end=None, internal_reply=None,
                 external_reply=None):
        self.state = state
        self.external_audience = external_audience
        self.start = start
        self.end = end
        self.internal_reply = internal_reply
        self.external_reply = external_reply

    def clean(self, version: Any = None) -> None:
        """exchangelib's checks, before anything is sent."""
        from .fields import UTC

        if self.state not in self.STATE_CHOICES:
            raise ValueError(f"'state' must be one of {self.STATE_CHOICES}, not {self.state!r}")
        if self.external_audience is None:
            self.external_audience = "All"  # exchangelib's default
        if self.external_audience not in self.EXTERNAL_AUDIENCE_CHOICES:
            raise ValueError(f"'external_audience' must be one of {self.EXTERNAL_AUDIENCE_CHOICES}, not "
                             f"{self.external_audience!r}")
        for name in ("start", "end"):
            value = getattr(self, name)
            if value is not None and (not isinstance(value, dt.datetime) or value.utcoffset() is None):
                raise ValueError(f"'{name}' must be a timezone-aware datetime, not {value!r}")
        if self.state == self.SCHEDULED:
            if not self.start or not self.end:
                raise ValueError(f"'start' and 'end' must be set when state is {self.SCHEDULED!r}")
            if self.start >= self.end:
                raise ValueError("'start' must be before 'end'")
            if self.end < dt.datetime.now(tz=dt.timezone.utc):
                raise ValueError("'end' must be in the future")
            self.start = self.start.astimezone(UTC)
            self.end = self.end.astimezone(UTC)
        if self.state != self.DISABLED and (not self.internal_reply or not self.external_reply):
            raise ValueError(f"'internal_reply' and 'external_reply' must be set when state is not "
                             f"{self.DISABLED!r}")

    # exchangelib compares only what the server keeps: the state of disabled settings, everything but
    # the window of enabled ones, everything of scheduled ones
    def _relevant(self) -> tuple:
        if self.state == self.DISABLED:
            names: tuple[str, ...] = ("state",)
        elif self.state != self.SCHEDULED:
            names = tuple(n for n in FIELDS if n not in ("start", "end"))
        else:
            names = FIELDS
        return tuple(getattr(self, n) for n in names)

    def __hash__(self) -> int:
        return hash(self._relevant())

    def __eq__(self, other: Any) -> bool:
        if not isinstance(other, OofSettings):
            return NotImplemented
        return self.state == other.state and self._relevant() == other._relevant()

    def __repr__(self) -> str:
        return f"OofSettings({', '.join(f'{n}={getattr(self, n)!r}' for n in FIELDS)})"

    # --- Graph ----------------------------------------------------------------------------------

    @classmethod
    def from_graph(cls, data: dict[str, Any]) -> OofSettings:
        return cls(
            state=STATES.get(data.get("status"), data.get("status")),
            external_audience=AUDIENCES.get(data.get("externalAudience"), data.get("externalAudience")),
            start=_when(data.get("scheduledStartDateTime")),
            end=_when(data.get("scheduledEndDateTime")),
            internal_reply=data.get("internalReplyMessage") or None,
            external_reply=data.get("externalReplyMessage") or None,
        )

    def to_graph(self) -> dict[str, Any]:
        self.clean()
        body: dict[str, Any] = {
            "status": {v: k for k, v in STATES.items()}[self.state],
            "externalAudience": {v: k for k, v in AUDIENCES.items()}[self.external_audience],
            "internalReplyMessage": self.internal_reply or "",  # exchangelib sends an empty reply too
            "externalReplyMessage": self.external_reply or "",
        }
        for name, key in (("start", "scheduledStartDateTime"), ("end", "scheduledEndDateTime")):
            value = getattr(self, name)
            if value is not None:
                utc = value.astimezone(dt.timezone.utc).replace(tzinfo=None)
                body[key] = {"dateTime": utc.isoformat(), "timeZone": "UTC"}
        return body


def _when(value: Any) -> Any:
    from .fields import UTC, EWSDateTime, EWSTimeZone, _parse_datetime

    if not value or not value.get("dateTime"):
        return None
    zone = EWSTimeZone.from_ms_id(value.get("timeZone") or "UTC")
    local = _parse_datetime(value["dateTime"]).replace(tzinfo=None).replace(tzinfo=zone)
    return EWSDateTime.from_datetime(local.astimezone(UTC))


def read(account: Any) -> OofSettings:
    path = f"{account.mailbox_path}/mailboxSettings/automaticRepliesSetting"
    request = GraphRequest("GET", path, mailbox=account.primary_smtp_address)
    data = _send(account, request, "MailboxSettings.Read")
    return OofSettings.from_graph(data or {})


def write(account: Any, value: Any) -> None:
    if not isinstance(value, OofSettings):
        raise ValueError(f"'value' must be an OofSettings instance, not {type(value).__name__}")
    body = {"automaticRepliesSetting": value.to_graph()}
    request = GraphRequest("PATCH", f"{account.mailbox_path}/mailboxSettings", json=body,
                           mailbox=account.primary_smtp_address)
    _send(account, request, "MailboxSettings.ReadWrite")


def _send(account: Any, request: GraphRequest, permission: str) -> Any:
    try:
        return account.transport.send(request).json
    except errors.ErrorAccessDenied as exc:
        from .items._permissions import missing_permission

        raise missing_permission(exc, permission, account) from exc
