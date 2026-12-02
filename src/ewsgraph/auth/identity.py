"""exchangelib's Identity: which mailbox an app-only token acts for.

exchangelib puts it in the X-AnchorMailbox header. Graph names the mailbox in the URL instead
(/users/{smtp}, from Account.primary_smtp_address), so OAuth2Credentials only keeps it.
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(kw_only=True)
class Identity:
    primary_smtp_address: str | None = None
    smtp_address: str | None = None
    upn: str | None = None
    sid: str | None = None
