"""Turn MSAL error responses into exceptions that name the error code and the fix.

MSAL does not raise when Entra ID refuses a token: `acquire_token_for_client` returns a dict such as
{"error": "invalid_client", "error_description": "AADSTS7000215: Invalid client secret ...",
"error_codes": [7000215], "trace_id": "...", "correlation_id": "..."}. `error_from_msal` turns that
dict into an `ewsgraph.errors.AuthenticationError` whose message carries the OAuth error, the AADSTS
number, Entra's own description and a concrete fix.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from typing import Any

from ..errors import AuthenticationError

_CONSENT_FIX = (
    "in Entra ID > App registrations > your app > API permissions, add Microsoft Graph *application* "
    "permissions (Mail.ReadWrite and Mail.Send; Calendars.ReadWrite for calendars) and press "
    "'Grant admin consent'."
)

# AADSTS number -> fix. Only codes that client-credentials (app-only) sign-in actually returns; the
# delegated sign-in looks in _DELEGATED_AADSTS_FIXES first.
_AADSTS_FIXES: dict[int, str] = {
    7000215: (
        "client_secret is wrong. Pass the secret's *Value* (shown once, when the secret is created), "
        "not its 'Secret ID'. If the value is lost, create a new client secret under "
        "Certificates & secrets."
    ),
    7000222: "the client secret has expired. Create a new one under Certificates & secrets.",
    7000218: "the request carried neither a client secret nor a certificate. Pass one of them.",
    700016: (
        "no app with this client_id exists in this tenant. Check that client_id is the "
        "'Application (client) ID' (not the Object ID) and that tenant_id is the tenant where the app "
        "is registered; a multi-tenant app also needs admin consent in the customer's tenant."
    ),
    7000229: "the app has no service principal in this tenant: an admin of the tenant must consent; "
    + _CONSENT_FIX,
    65001: "admin consent is missing: " + _CONSENT_FIX,
    7000112: "the app (or its service principal) is disabled in this tenant. An admin must re-enable it.",
    90002: (
        "tenant_id does not exist. Use the 'Directory (tenant) ID' GUID from the app registration's "
        "Overview page, or the tenant's primary domain (contoso.onmicrosoft.com)."
    ),
    900023: (
        "tenant_id is malformed. Use the 'Directory (tenant) ID' GUID or a verified domain of the "
        "tenant, without 'https://' or a path."
    ),
    700027: (
        "the certificate does not match the app: upload this certificate's public part under "
        "Certificates & secrets, and pass the thumbprint shown there (SHA-1) with the matching "
        "private key."
    ),
    700024: "the client assertion is outside its validity window: fix this machine's clock (use NTP).",
    500011: (
        "Microsoft Graph is not available in this tenant. National clouds (GCC High, DoD, China) use "
        "other endpoints, which ewsgraph does not support yet."
    ),
    70011: "the scope was rejected. ewsgraph always asks for https://graph.microsoft.com/.default.",
    53003: (
        "a Conditional Access policy for workload identities blocked the sign-in. Ask the tenant admin "
        "to allow this app (for example from this machine's IP range)."
    ),
    50196: "too many token requests in a short time. Reuse one credentials object instead of new ones.",
}

_DELEGATED_CONSENT_FIX = (
    "in Entra ID > App registrations > your app > API permissions, add Microsoft Graph *delegated* "
    "permissions (Mail.ReadWrite and Mail.Send; Calendars.ReadWrite for calendars; offline_access) and "
    "press 'Grant admin consent', or let the user accept the consent screen in an interactive sign-in "
    "(O365InteractiveConfiguration)."
)
_SIGN_IN_AGAIN = (
    "sign in again to get a new authorization code or refresh token: ewsgraph cannot renew this one."
)
_MFA_FIX = (
    "this sign-in needs multi-factor authentication or another interactive step (Conditional Access), "
    "which a password (OAuth2LegacyCredentials) or a stored refresh token cannot do. Sign in in a browser: "
    "O365InteractiveConfiguration(client_id, username, tenant_id=...) or the authorization code flow "
    "(OAuth2AuthorizationCodeCredentials)."
)

# AADSTS number -> fix for delegated sign-in (signed in as a user); looked up before _AADSTS_FIXES.
_DELEGATED_AADSTS_FIXES: dict[int, str] = {
    50076: _MFA_FIX,
    50079: _MFA_FIX,
    50072: _MFA_FIX,
    50158: _MFA_FIX,
    50126: "the username or password is wrong.",
    50034: "this user does not exist in the tenant: check the username (the UPN) and tenant_id.",
    50053: (
        "the account is locked after too many failed sign-ins, or the sign-in was blocked. Wait, or ask "
        "an admin."
    ),
    50055: "the user's password has expired: the user must change it (https://myaccount.microsoft.com).",
    50057: "the user account is disabled in Entra ID.",
    65001: "the delegated permissions have no consent: " + _DELEGATED_CONSENT_FIX,
    7000229: "the app has no service principal in this tenant: " + _DELEGATED_CONSENT_FIX,
    7000218: (
        "the app registration is confidential, so the token request needs its client secret: pass "
        "client_secret=, or turn on 'Allow public client flows' under Authentication of the app registration."
    ),
    50011: (
        "the redirect URI does not match the app registration: pass redirect_uri= exactly as it is "
        "registered under Authentication (for O365InteractiveConfiguration, add http://localhost under "
        "'Mobile and desktop applications')."
    ),
    500113: "the app registration has no redirect URI: add one under Authentication.",
    54005: (
        "this authorization code was redeemed before, and a code works once. Get a new code, or keep the "
        "refresh_token of the first token (on_token_auto_refreshed receives it)."
    ),
    70008: (
        "the authorization code or refresh token has expired (a code lives about 10 minutes): "
        + _SIGN_IN_AGAIN
    ),
    700082: "the refresh token expired after 90 days without use: " + _SIGN_IN_AGAIN,
    50173: "the refresh token was revoked (password change or an admin revoked sessions): " + _SIGN_IN_AGAIN,
    70043: "a Conditional Access sign-in frequency policy ended this session: " + _SIGN_IN_AGAIN,
    50194: (
        "the app registration is single-tenant, so it cannot sign in through /common or /organizations: "
        "pass tenant_id= (the 'Directory (tenant) ID' GUID or the tenant's domain)."
    ),
    50020: "the user is not a member of this tenant: pass the tenant_id of the user's home tenant.",
    53003: (
        "a Conditional Access policy blocked this sign-in (device, location or app rules). The tenant's "
        "sign-in logs name the policy; ask the admin."
    ),
    700016: (
        "no app with this client_id exists in this tenant. Check that client_id is the "
        "'Application (client) ID' (not the Object ID) and that tenant_id is the user's tenant."
    ),
}

_DELEGATED_OAUTH_FIXES: dict[str, str] = {
    "invalid_grant": "the authorization code, refresh token or password was refused: " + _SIGN_IN_AGAIN,
    "interaction_required": _MFA_FIX,
    "consent_required": "the delegated permissions have no consent: " + _DELEGATED_CONSENT_FIX,
    "access_denied": "the sign-in was cancelled, or the user declined the consent screen.",
    "invalid_client": (
        "the client secret is wrong or expired for this client_id, or the app expects one: check "
        "Certificates & secrets of the app registration."
    ),
}

# OAuth 2.0 error -> fix, used when the AADSTS number is missing or unknown.
_OAUTH_FIXES: dict[str, str] = {
    "invalid_client": (
        "the client secret or certificate is wrong or expired for this client_id. Check them under "
        "Certificates & secrets of the app registration."
    ),
    "unauthorized_client": (
        "the app is not usable in this tenant: check client_id and tenant_id, that the app is enabled, "
        "and that an admin has consented."
    ),
    "invalid_request": "check that client_id and tenant_id are correct.",
    "invalid_scope": "the scope was rejected. ewsgraph always asks for https://graph.microsoft.com/.default.",
    "access_denied": "access was denied: check admin consent and Conditional Access. " + _CONSENT_FIX,
    "invalid_resource": "Microsoft Graph is not available in this tenant (national cloud?).",
    "temporarily_unavailable": "Entra ID is temporarily unavailable. Retry later.",
    "server_error": "Entra ID had an internal error. Retry later.",
}

_GENERIC_FIX = "check client_id, tenant_id and the client secret or certificate of the app registration."
_DELEGATED_GENERIC_FIX = (
    "check client_id, tenant_id, the client secret (if the app has one) and the app's delegated Microsoft "
    "Graph permissions."
)

_AADSTS_RE = re.compile(r"AADSTS(\d+)")
# Entra appends "Trace ID: ... Correlation ID: ... Timestamp: ..." to every description.
_TRAILER_RE = re.compile(r"\s*(Trace ID:|Correlation ID:|Timestamp:).*", re.DOTALL)

# Keys of an MSAL error dict that are safe to keep on the exception (no secrets, no tokens).
_SAFE_KEYS = ("error", "error_description", "error_codes", "error_uri", "trace_id", "correlation_id",
              "timestamp", "suberror", "claims")


def _aadsts_code(result: Mapping[str, Any], description: str) -> int | None:
    codes = result.get("error_codes")
    if isinstance(codes, (list, tuple)) and codes:
        try:
            return int(codes[0])
        except (TypeError, ValueError):
            pass
    match = _AADSTS_RE.search(description)
    return int(match.group(1)) if match else None


def error_from_msal(
    result: Mapping[str, Any] | None,
    *,
    client_id: str | None,
    tenant_id: str | None,
    delegated: bool = False,
    user: str | None = None,
) -> AuthenticationError:
    """Build the exception for an MSAL result that holds no access token. `delegated` picks the fixes
    for a sign-in as a user (`user`, when known, is named in the message)."""
    result = result if isinstance(result, Mapping) else {}
    error = str(result.get("error") or "no_token")
    description = str(result.get("error_description") or "")
    aadsts = _aadsts_code(result, description)
    short = _TRAILER_RE.sub("", description).strip()
    if aadsts is not None and short.startswith(f"AADSTS{aadsts}:"):
        short = short[len(f"AADSTS{aadsts}:") :].strip()
    if not result:
        short = "MSAL returned no token and no error."

    if delegated:
        hint = (
            (aadsts is not None and (_DELEGATED_AADSTS_FIXES.get(aadsts) or _AADSTS_FIXES.get(aadsts)))
            or _DELEGATED_OAUTH_FIXES.get(error)
            or _OAUTH_FIXES.get(error)
            or _DELEGATED_GENERIC_FIX
        )
    else:
        hint = (aadsts is not None and _AADSTS_FIXES.get(aadsts)) or _OAUTH_FIXES.get(error) or _GENERIC_FIX
    label = f"{error} (AADSTS{aadsts})" if aadsts is not None else error
    who = f"user {user!r}, " if user else ""
    message = (
        f"Microsoft Entra ID refused a Microsoft Graph token for {who}client_id {client_id!r} "
        f"in tenant {tenant_id!r}: {label}"
    )
    if short:
        message = f"{message}: {short}"
    if not message.endswith("."):
        message += "."
    message = f"{message} Fix: {hint}"
    body = {k: result[k] for k in _SAFE_KEYS if k in result}
    return AuthenticationError(
        message,
        code=error,
        hint=hint,
        aadsts=aadsts,
        description=description,
        correlation_id=result.get("correlation_id"),
        trace_id=result.get("trace_id"),
        body=body,
    )
