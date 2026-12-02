"""App-only credential classes with exchangelib 5.6 names and signatures, backed by MSAL.

Every class here implements `ewsgraph.contracts.TokenProvider`: `client_id`, `tenant_id` and
`get_token(force_refresh=False, rejected_token=None) -> str` returning a bearer token for Microsoft
Graph. The delegated ones (signed in as a user) are in ewsgraph.auth.delegated.
"""

from __future__ import annotations

import logging
import re
import threading
import time
from collections.abc import Mapping
from typing import Any

from ..contracts import GRAPH_SCOPE
from ..errors import AuthenticationError, TransportError, UnsupportedCredentials
from .certificate import msal_client_credential
from .jwt import decode_payload, token_claims
from .token_errors import error_from_msal

log = logging.getLogger("ewsgraph.auth")

AUTHORITY_HOST = "https://login.microsoftonline.com"

_GUID = re.compile(r"[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}")
_DOMAIN = re.compile(r"(?=.{1,253}$)[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9-]{1,63})+")
_MULTI_TENANT_ALIASES = ("common", "organizations", "consumers")

_APP_PERMISSIONS_HINT = (
    "Microsoft Graph application permissions (Mail.ReadWrite and Mail.Send; Calendars.ReadWrite for "
    "calendars) with admin consent in Entra ID"
)


class BaseCredentials:
    """Base class of all credential classes (exchangelib name)."""


class Credentials(BaseCredentials):
    """exchangelib's username/password credentials. Rejected: Graph never accepts basic auth."""

    EMAIL = "email"
    DOMAIN = "domain"
    UPN = "upn"

    def __init__(self, username: str, password: str):
        raise UnsupportedCredentials(
            "Credentials(username, password) is basic auth, which Exchange Online has turned off; "
            "Microsoft Graph accepts only OAuth 2.0 tokens.",
            reason="Basic authentication is disabled in Exchange Online, and Microsoft Graph accepts "
            "only OAuth 2.0 bearer tokens.",
            replacement=(
                "OAuth2Credentials(client_id, client_secret, tenant_id) from an Entra ID app "
                f"registration that has {_APP_PERMISSIONS_HINT}."
            ),
        )


def _check_text(value: Any, name: str) -> None:
    if value is not None and not isinstance(value, str):
        raise TypeError(f"{name} must be a str, not {type(value).__name__}")
    if value is not None and not value.strip():
        raise ValueError(f"{name} is empty (an unset environment variable?)")


def _check_tenant(tenant_id: Any) -> None:
    _check_text(tenant_id, "tenant_id")
    if tenant_id is None:
        raise ValueError(
            "tenant_id is required for app-only (client credentials) tokens. Pass the "
            "'Directory (tenant) ID' GUID from the app registration's Overview page in Entra ID, or "
            "the tenant's primary domain, e.g. OAuth2Credentials(client_id, client_secret, "
            "tenant_id='contoso.onmicrosoft.com')."
        )
    if tenant_id.lower() in _MULTI_TENANT_ALIASES:
        raise ValueError(
            f"tenant_id={tenant_id!r} cannot issue app-only tokens: pass the 'Directory (tenant) ID' "
            "GUID or the primary domain of the tenant whose mailboxes you read."
        )
    if not (_GUID.fullmatch(tenant_id) or _DOMAIN.fullmatch(tenant_id)):
        raise ValueError(
            f"tenant_id={tenant_id!r} is neither a GUID nor a domain name. Pass only the "
            "'Directory (tenant) ID' GUID or the primary domain, without 'https://' or a path."
        )


def _expiry_of(token: Mapping[str, Any] | None) -> float | None:
    """Absolute expiry (Unix time) of an exchangelib/oauthlib OAuth2Token dict, or None if unknown."""
    if token is None:
        return None
    for key, relative in (("expires_at", False), ("expires_in", True)):
        value = token.get(key)
        if value is None or isinstance(value, bool):
            continue
        try:
            seconds = float(value)
        except (TypeError, ValueError):
            continue
        return time.time() + seconds if relative else seconds
    try:
        exp = token_claims(token["access_token"])["exp"]
    except (KeyError, TypeError, ValueError):
        return None
    return float(exp) if exp is not None else None


class BaseOAuth2Credentials(BaseCredentials):
    """Shared OAuth 2.0 state: the exchangelib attributes, a lock and the supplied access_token.

    `access_token` is an exchangelib/oauthlib OAuth2Token dict ({"access_token": ..., "expires_at"
    or "expires_in": ...}). It is used until it expires (EXPIRY_MARGIN seconds early) or the
    transport reports it rejected (get_token(force_refresh=True, rejected_token=<it>), or
    force_refresh=True alone). A rejected token string is never handed out again, even if it is
    set once more.
    """

    EXPIRY_MARGIN = 60.0  # seconds before expiry at which a supplied token counts as expired
    REJECTED_KEEP = 8  # how many rejected supplied token strings are remembered
    delegated = False  # True for the credentials that sign in as a user (ewsgraph.auth.delegated)

    def __init__(
        self,
        client_id: str | None,
        client_secret: str | None = None,
        tenant_id: str | None = None,
        identity: Any = None,
        access_token: dict[str, Any] | None = None,
    ):
        self._lock = threading.RLock()
        # supplied token strings the transport reported as rejected, newest last
        self._rejected: tuple[str, ...] = ()
        self.client_id = client_id
        self.client_secret = client_secret
        self.tenant_id = tenant_id
        self.identity = identity
        self.access_token = access_token

    # --- exchangelib-compatible surface ----------------------------------------------------------

    @property
    def lock(self) -> threading.RLock:
        return self._lock

    @property
    def access_token(self) -> dict[str, Any] | None:
        return self._access_token

    @access_token.setter
    def access_token(self, access_token: dict[str, Any] | None) -> None:
        if access_token is not None:
            if not isinstance(access_token, dict):
                raise TypeError(
                    "access_token must be an OAuth2Token dict like {'access_token': '...', "
                    f"'expires_at': 1767225600}}, not {type(access_token).__name__}"
                )
            value = access_token.get("access_token")
            if not isinstance(value, str) or not value:
                raise ValueError("access_token dict has no 'access_token' string")
        self._access_token = access_token
        self._supplied_expires_at = _expiry_of(access_token)

    def on_token_auto_refreshed(self, access_token: dict[str, Any]) -> None:
        """Set a new access_token under the lock (exchangelib API)."""
        with self._lock:
            self.access_token = access_token

    def refresh(self, session: Any = None) -> None:
        """Hook (exchangelib API): called when the supplied token is expired or rejected and these
        credentials cannot get a new one themselves. A subclass may set `self.access_token` here.
        `session` is always None in ewsgraph."""

    @property
    def scope(self) -> list[str]:
        return [GRAPH_SCOPE]

    @property
    def authority(self) -> str:
        return f"{AUTHORITY_HOST}/{self.tenant_id or 'common'}"

    @property
    def token_url(self) -> str:
        return f"{self.authority}/oauth2/v2.0/token"

    def __str__(self) -> str:
        return self.client_id or ""

    def __repr__(self) -> str:
        return f"{self.__class__.__name__}({self.client_id!r}, '********')"

    def __getstate__(self) -> dict[str, Any]:
        # Neither the lock nor the MSAL app pickles; the copy builds its own app on first use.
        state = self.__dict__.copy()
        del state["_lock"]
        if "_app" in state:
            state["_app"] = None
        return state

    def __setstate__(self, state: dict[str, Any]) -> None:
        self.__dict__.update(state)
        self._lock = threading.RLock()

    # --- supplied token ---------------------------------------------------------------------------

    def _supplied_token(self) -> str | None:
        """The supplied access token if it is still usable, else None. Call with the lock held."""
        token = self._access_token
        if token is None:
            return None
        value = token["access_token"]
        if value in self._rejected:
            return None
        expires_at = self._supplied_expires_at
        if expires_at is not None and expires_at - time.time() <= self.EXPIRY_MARGIN:
            return None
        return value

    def _reject_supplied(self, rejected_token: str | None) -> None:
        """Mark the supplied token as rejected: if it equals rejected_token, or (None) whatever it is.

        Call with the lock held. A supplied token that differs from rejected_token was set after
        the refused one (by another caller or the refresh hook) and stays usable.
        """
        token = self._access_token
        if token is None:
            return
        value = token["access_token"]
        if (rejected_token is None or value == rejected_token) and value not in self._rejected:
            self._rejected = (*self._rejected, value)[-self.REJECTED_KEEP :]

    def _token_from_refresh_hook(self) -> str:
        self.refresh(session=None)
        token = self._supplied_token()
        if token is not None:
            return token
        if self._access_token is None:
            reason, code = "they have no access_token", "no_token"
        elif self._access_token["access_token"] in self._rejected:
            reason, code = "Microsoft Graph rejected the supplied access_token", "token_rejected"
        else:
            reason, code = "the supplied access_token has expired", "token_expired"
        raise AuthenticationError(
            f"No usable Microsoft Graph token for client_id {self.client_id!r}: {reason}, and these "
            "credentials have no client_secret or certificate to get a new one.",
            code=code,
            hint="pass client_secret= or certificate= (with tenant_id) so ewsgraph can get tokens, "
            "or set a fresh access_token (override refresh() to do it on demand).",
        )


class OAuth2Credentials(BaseOAuth2Credentials):
    """App-only (client credentials) sign-in with a client secret or a certificate.

    Signature of exchangelib 5.6, plus the keyword-only `certificate` extension::

        OAuth2Credentials(client_id, client_secret, tenant_id)
        OAuth2Credentials(client_id, tenant_id=tid, certificate={
            "private_key": pem, "thumbprint": "A1B2...",   # SHA-1, as Entra ID shows it
            "public_certificate": cert_pem,                # optional: Subject Name/Issuer auth
            "passphrase": "...",                           # optional: encrypted private_key
        })
        OAuth2Credentials(client_id, access_token={"access_token": jwt, "expires_at": ts})

    Tokens come from msal.ConfidentialClientApplication (one per credentials object, created on the
    first get_token because MSAL contacts Entra ID while it is built) with scope
    https://graph.microsoft.com/.default. MSAL's in-memory cache serves them and renews them five
    minutes before expiry. get_token is thread-safe: one lock serialises it, so concurrent cache
    misses fetch once, and a burst of 401s on one token (each caller passing rejected_token) fetches
    once too.
    """

    TOKEN_TIMEOUT = 30.0  # seconds for each HTTP call to Entra ID

    def __init__(
        self,
        client_id: str | None,
        client_secret: str | None = None,
        tenant_id: str | None = None,
        identity: Any = None,
        access_token: dict[str, Any] | None = None,
        *,
        certificate: Mapping[str, Any] | None = None,
    ):
        if isinstance(client_secret, Mapping):
            raise TypeError(
                "client_secret must be a str. For certificate auth pass "
                "certificate={'private_key': ..., 'thumbprint': ...} instead."
            )
        _check_text(client_secret, "client_secret")
        _check_text(client_id, "client_id")
        if client_secret is not None and certificate is not None:
            raise ValueError("pass either client_secret or certificate, not both")
        msal_credential: Any = None
        if certificate is not None:
            msal_credential = msal_client_credential(certificate)
        elif client_secret is not None:
            msal_credential = client_secret
        if msal_credential is not None:
            if client_id is None:
                raise ValueError(
                    "client_id is required: pass the 'Application (client) ID' of the app registration"
                )
            _check_tenant(tenant_id)
        elif access_token is None:
            raise ValueError(
                "OAuth2Credentials needs client_secret or certificate (app-only sign-in), or an "
                "access_token to use as is. Example: OAuth2Credentials(client_id, client_secret, tenant_id)."
            )
        elif tenant_id is not None:
            _check_text(tenant_id, "tenant_id")
        super().__init__(client_id, client_secret, tenant_id, identity, access_token)
        self.certificate = msal_credential if certificate is not None else None
        self._msal_credential = msal_credential
        self._app: Any = None
        self._msal_token: str | None = None  # last token MSAL returned = the one its cache holds
        self._roles_checked = False

    @property
    def can_acquire(self) -> bool:
        """True when these credentials can get new tokens themselves (secret or certificate)."""
        return self._msal_credential is not None

    def get_token(self, force_refresh: bool = False, rejected_token: str | None = None) -> str:
        """A bearer token for Microsoft Graph (ewsgraph.contracts.TokenProvider).

        Order: the supplied access_token while it is valid; else MSAL (cache, then Entra ID).

        After a 401 the transport passes the token Graph refused as rejected_token. Only that
        token is discarded: a supplied token equal to it is never handed out again, and MSAL
        fetches a new token only if its cached token is the refused one. If another caller already
        replaced it, the current token is returned without a fetch, so a burst of 401s on one
        token costs one fetch, while a freshly issued token that is refused in turn is replaced.
        rejected_token is honoured with force_refresh=False too: a refused token is never valid.
        force_refresh=True without rejected_token discards whatever is cached: the supplied token
        counts as rejected and MSAL always fetches from Entra ID.
        Raises AuthenticationError when Entra ID refuses, TransportError when it is unreachable.
        """
        with self._lock:
            if rejected_token is not None:
                self._reject_supplied(rejected_token)
                force_fetch = rejected_token == self._msal_token
            elif force_refresh:
                self._reject_supplied(None)
                force_fetch = True
            else:
                force_fetch = False
            supplied = self._supplied_token()
            if supplied is not None:
                return supplied
            if not self.can_acquire:
                return self._token_from_refresh_hook()
            return self._acquire(force_fetch)

    # --- MSAL ---------------------------------------------------------------------------------------

    def _new_app(self) -> Any:
        import msal

        return build_msal_app(
            msal.ConfidentialClientApplication,
            self,
            client_credential=self._msal_credential,
            timeout=self.TOKEN_TIMEOUT,
        )

    def _acquire(self, force_fetch: bool) -> str:
        """Get a token from MSAL; force_fetch skips its cache. Call with the lock held."""
        if self._app is None:
            self._app = self._new_app()
        app = self._app
        try:
            if force_fetch:
                # acquire_token_for_client refuses force_refresh; emptying its cache is MSAL's way.
                # The first call per app also GETs Entra's instance metadata (authority aliases).
                self._msal_token = None
                app.remove_tokens_for_client()
            result = app.acquire_token_for_client(scopes=self.scope)
        except OSError as exc:
            raise TransportError(
                f"Could not reach Microsoft Entra ID at {self.authority} to get a token: {exc}"
            ) from exc
        if not isinstance(result, Mapping) or "error" in result or not result.get("access_token"):
            raise error_from_msal(result, client_id=self.client_id, tenant_id=self.tenant_id)
        token = result["access_token"]
        self._msal_token = token
        if force_fetch or result.get("token_source") == "identity_provider":
            log.debug("Got a new Microsoft Graph token for client_id %s", self.client_id)
            self._check_roles(token)
        return token

    def _check_roles(self, token: str) -> None:
        """Log once if a fresh app-only token carries no application permissions (no admin consent)."""
        if self._roles_checked:
            return
        try:
            payload = decode_payload(token)
        except ValueError:
            return  # not a JWT (tests, or an opaque token): nothing to check
        self._roles_checked = True
        if not payload.get("roles"):
            log.warning(
                "The Microsoft Graph token for client_id %s has no application permissions (its "
                "'roles' claim is empty), so Graph will answer 401/403. Fix: add %s.",
                self.client_id,
                _APP_PERMISSIONS_HINT,
            )


def build_msal_app(factory: Any, credentials: BaseOAuth2Credentials, **kwargs: Any) -> Any:
    """factory(client_id, authority=..., **kwargs), an MSAL client application, with its errors
    turned into ewsgraph's: MSAL contacts Entra ID while it is built (tenant discovery)."""
    try:
        return factory(credentials.client_id, authority=credentials.authority, **kwargs)
    except ValueError as exc:
        # MSAL raises ValueError when tenant discovery answers 4xx: the tenant does not exist.
        text = str(exc)
        if "authority" in text.lower() or "tenant" in text.lower():
            raise AuthenticationError(
                f"Microsoft Entra ID does not know tenant {credentials.tenant_id!r} (client_id "
                f"{credentials.client_id!r}). Fix: use the 'Directory (tenant) ID' GUID from the app "
                "registration's Overview page, or the tenant's primary domain.",
                code="invalid_tenant",
                hint="check tenant_id",
                description=text,
            ) from exc
        raise
    except OSError as exc:  # requests' exceptions are OSErrors
        raise TransportError(
            f"Could not reach Microsoft Entra ID at {credentials.authority} to get a token: {exc}"
        ) from exc
