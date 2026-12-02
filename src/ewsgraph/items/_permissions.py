"""403 -> MissingPermission, shared by the item mixins (wave-2 review L3). Integrator-owned.

Keeps status/code/request_id/headers/body, the transport's `outcome_unknown` flag, and redacts URL
queries in the text (custom transports may not have redacted it already).
"""

from __future__ import annotations

from .._redaction import redact_url_queries
from ..errors import ErrorAccessDenied, MissingPermission


def permission_hint(account, permission: str) -> str:
    """What to grant for a 403, for app-only or for delegated (signed-in user) credentials."""
    credentials = getattr(getattr(account, "config", None), "credentials", None)
    if getattr(credentials, "delegated", False):
        return (
            f"Add the delegated Microsoft Graph permission {permission} to the app registration, with "
            f"consent. For a mailbox other than the signed-in user's, the app needs {permission}.Shared "
            "and the user needs access to that mailbox in Exchange (Full Access, Send As or folder "
            "permissions)."
        )
    return (
        f"Grant the {permission} application permission (admin consent) and check that this mailbox is "
        "inside the app's RBAC for Applications scope."
    )


def missing_permission(exc: ErrorAccessDenied, permission: str, account) -> MissingPermission:
    mapped = MissingPermission(
        redact_url_queries(str(exc)),
        required=(permission,),
        hint=permission_hint(account, permission),
        status=exc.status,
        code=exc.code,
        request_id=exc.request_id,
        headers=exc.headers,
        body=exc.body,
    )
    mapped.outcome_unknown = bool(getattr(exc, "outcome_unknown", False))
    return mapped
