"""Delegated sign-in: ewsgraph works as a signed-in user, with exchangelib's three ways in.

- OAuth2AuthorizationCodeCredentials(authorization_code=None, client_id=..., client_secret=...,
  tenant_id=..., access_token=..., redirect_uri=...): redeems an authorization code once, or uses a
  token dict got elsewhere ({"access_token": ..., "refresh_token": ..., "expires_at": ...}), then
  renews the token with its refresh token.
- OAuth2LegacyCredentials(username, password, client_id=..., client_secret=..., tenant_id=...): the
  password flow (ROPC). Entra ID refuses it for accounts that must use MFA, as it does for exchangelib.
- O365InteractiveCredentials(client_id, username), which O365InteractiveConfiguration uses: a browser
  window to sign in (MSAL) when the object is created.

What differs from exchangelib, and why:
- The tokens are for Microsoft Graph: scope https://graph.microsoft.com/.default, i.e. the delegated
  Graph permissions the app registration has consent for (Mail.ReadWrite, Mail.Send,
  Calendars.ReadWrite ...). exchangelib asks for EWS. A user still reaches only what they may reach.
- A token dict saved by an exchangelib app (an EWS access token and its refresh token) keeps working:
  Graph refuses the EWS access token, so ewsgraph skips it and redeems the refresh token for a Graph
  one. Entra ID allows that, a refresh token belongs to the user and the app, not to one resource.
- Renewal also works without client_secret (an app registration that allows public client flows);
  exchangelib renews only with client_id and client_secret.
- redirect_uri (keyword): Entra ID needs the redirect URI of the authorization request when the code
  is redeemed; exchangelib does not send one.
- tenant_id for O365InteractiveConfiguration (keyword): a single-tenant app registration cannot sign in
  through /organizations, exchangelib's only authority.
- O365InteractiveCredentials renews its token with the refresh token from the sign-in; exchangelib's
  token stops working after about an hour.
- Each new token goes to on_token_auto_refreshed(token) as an exchangelib-style dict (access_token,
  refresh_token, token_type, expires_in, expires_at, scope), so an app that stores tokens by overriding
  it keeps working. Overrides should call super(), as in exchangelib.

The mailbox stays /users/{primary_smtp_address}: the signed-in user's own, or another mailbox the user
can open, for which the app needs the .Shared permissions (Mail.ReadWrite.Shared ...).
"""

from __future__ import annotations

import logging
import time
import warnings
from typing import Any

from ..contracts import GRAPH_SCOPE
from ..errors import AuthenticationError, TransportError
from ._pages import SIGN_IN_FAILED_TEMPLATE, SIGNED_IN_PAGE
from .credentials import AUTHORITY_HOST, BaseOAuth2Credentials, _check_text, _expiry_of, build_msal_app
from .jwt import decode_payload
from .token_errors import error_from_msal

log = logging.getLogger("ewsgraph.auth")

# The aud claim of a Microsoft Graph access token (v1 and v2 tokens).
GRAPH_AUDIENCES = frozenset(
    {"https://graph.microsoft.com", "https://graph.microsoft.com/", "00000003-0000-0000-c000-000000000000"}
)
_MSAL_SCOPES = [GRAPH_SCOPE]  # MSAL adds offline_access, openid and profile itself


def _audience(token: str) -> str | None:
    try:
        aud = decode_payload(token).get("aud")
    except ValueError:  # an opaque token: nothing to check, Graph decides
        return None
    return aud if isinstance(aud, str) else None


class _DelegatedCredentials(BaseOAuth2Credentials):
    """Tokens for a signed-in user: the supplied access_token while it is valid and for Graph, then the
    last token Entra ID issued, then a new one (refresh token first, then the subclass's own sign-in).
    get_token follows the rules of OAuth2Credentials.get_token for force_refresh and rejected_token."""

    TOKEN_TIMEOUT = 30.0  # seconds for each HTTP call to Entra ID
    delegated = True

    def __init__(
        self,
        client_id: str | None,
        client_secret: str | None = None,
        tenant_id: str | None = None,
        identity: Any = None,
        access_token: dict[str, Any] | None = None,
    ):
        _check_text(client_id, "client_id")
        _check_text(client_secret, "client_secret")
        _check_text(tenant_id, "tenant_id")
        self._refresh_token: str | None = None
        self._issued: tuple[str, float] | None = None  # the last token from Entra ID, its expiry
        self._app: Any = None
        self._audience_noted = False
        self._scopes_checked = False
        super().__init__(client_id, client_secret, tenant_id, identity, access_token)

    # --- the supplied token dict: an access token, a refresh token, or both ------------------------

    @property
    def access_token(self) -> dict[str, Any] | None:
        return self._access_token

    @access_token.setter
    def access_token(self, access_token: dict[str, Any] | None) -> None:
        if access_token is not None:
            if not isinstance(access_token, dict):
                raise TypeError(
                    "access_token must be an OAuth2Token dict like {'access_token': '...', "
                    f"'refresh_token': '...', 'expires_at': 1767225600}}, not {type(access_token).__name__}"
                )
            for key in ("access_token", "refresh_token"):
                value = access_token.get(key)
                if value is not None and (not isinstance(value, str) or not value):
                    raise ValueError(f"access_token dict: {key!r} must be a non-empty string")
            if not access_token.get("access_token") and not access_token.get("refresh_token"):
                raise ValueError("access_token dict has neither an 'access_token' nor a 'refresh_token'")
            if access_token.get("refresh_token"):
                self._refresh_token = access_token["refresh_token"]
        self._access_token = access_token
        has_access = bool(access_token and access_token.get("access_token"))
        self._supplied_expires_at = _expiry_of(access_token) if has_access else None

    def _supplied_token(self) -> str | None:
        token = self._access_token
        if not token or not token.get("access_token"):
            return None
        value = super()._supplied_token()
        if value is None:
            return None
        aud = _audience(value)
        if aud is not None and aud not in GRAPH_AUDIENCES:
            if not self._audience_noted:
                self._audience_noted = True
                log.info(
                    "The access_token of %s is for %s, not Microsoft Graph; ewsgraph gets a Graph token "
                    "with the refresh token instead.", type(self).__name__, aud
                )
            return None
        return value

    def _reject_supplied(self, rejected_token: str | None) -> None:
        token = self._access_token
        if token and token.get("access_token"):
            super()._reject_supplied(rejected_token)

    def _issued_token(self) -> str | None:
        if self._issued is None:
            return None
        value, expires_at = self._issued
        if value in self._rejected or expires_at - time.time() <= self.EXPIRY_MARGIN:
            return None
        return value

    def _reject(self, rejected_token: str | None) -> None:
        self._reject_supplied(rejected_token)
        if self._issued and (rejected_token is None or self._issued[0] == rejected_token):
            if self._issued[0] not in self._rejected:
                self._rejected = (*self._rejected, self._issued[0])[-self.REJECTED_KEEP :]
            self._issued = None

    # --- TokenProvider ---------------------------------------------------------------------------

    def get_token(self, force_refresh: bool = False, rejected_token: str | None = None) -> str:
        """A bearer token for Microsoft Graph as the signed-in user (ewsgraph.contracts.TokenProvider).

        After a 401 the transport passes the refused token as rejected_token; it is never handed out
        again, and a new token is fetched only if the current one is the refused one.
        force_refresh=True without rejected_token always fetches a new token.
        Raises AuthenticationError when Entra ID refuses, TransportError when it is unreachable.
        """
        with self._lock:
            if rejected_token is not None:
                self._reject(rejected_token)
            elif force_refresh:
                self._reject(None)
            for value in (self._supplied_token(), self._issued_token()):
                if value is not None:
                    return value
            return self._renew()

    # --- getting a new token -----------------------------------------------------------------------

    @property
    def _user(self) -> str | None:
        """The user name for error messages, when the credentials know it."""
        return getattr(self, "username", None)

    def _has_new_grant(self) -> bool:
        """True when _sign_in has something newer than the refresh token (an unused code)."""
        return False

    def _sign_in(self) -> dict[str, Any] | None:
        """The subclass's own way to a token (code, password, MSAL account), or None if it has none."""
        return None

    def _renew(self) -> str:
        """Call with the lock held."""
        if self._has_new_grant():
            return self._accept(self._sign_in())
        refused = None
        if self._refresh_token and self.client_id:
            result = self._call(
                lambda app: app.acquire_token_by_refresh_token(self._refresh_token, scopes=_MSAL_SCOPES)
            )
            if _ok(result):
                return self._accept(result)
            refused = result
        result = self._sign_in()
        if result is not None:
            if refused is not None:
                log.info("The refresh token was refused (%s); signing in again", refused.get("error"))
            return self._accept(result)
        if refused is not None:
            raise self._error(refused)
        return self._token_from_refresh_hook()

    def _accept(self, result: Any) -> str:
        """Keep a token MSAL returned and hand it to on_token_auto_refreshed. Call with the lock held."""
        if not _ok(result):
            raise self._error(result)
        now = time.time()
        try:
            expires_in = float(result.get("expires_in") or 3600)
        except (TypeError, ValueError):
            expires_in = 3600.0
        self._refresh_token = result.get("refresh_token") or self._refresh_token
        scope = result.get("scope")
        token: dict[str, Any] = {
            "access_token": result["access_token"],
            "token_type": result.get("token_type") or "Bearer",
            "expires_in": int(expires_in),
            "expires_at": now + expires_in,
            "scope": scope.split() if isinstance(scope, str) else list(scope or []),
        }
        if self._refresh_token:
            token["refresh_token"] = self._refresh_token
        self._issued = (token["access_token"], now + expires_in)
        log.debug("Got a new Microsoft Graph token as a user for client_id %s", self.client_id)
        self._check_scopes(token["access_token"])
        self.on_token_auto_refreshed(token)
        return token["access_token"]

    def _call(self, request: Any) -> Any:
        """request(app) on the MSAL app, with network errors as TransportError."""
        if self._app is None:
            self._app = self._new_app()
        try:
            return request(self._app)
        except OSError as exc:  # requests' exceptions are OSErrors
            raise TransportError(
                f"Could not reach Microsoft Entra ID at {self.authority} to get a token: {exc}"
            ) from exc

    def _new_app(self) -> Any:
        import msal

        if self.client_secret is not None:
            return build_msal_app(
                msal.ConfidentialClientApplication,
                self,
                client_credential=self.client_secret,
                timeout=self.TOKEN_TIMEOUT,
            )
        return build_msal_app(msal.PublicClientApplication, self, timeout=self.TOKEN_TIMEOUT)

    def _error(self, result: Any) -> AuthenticationError:
        return error_from_msal(
            result, client_id=self.client_id, tenant_id=self.tenant_id, delegated=True, user=self._user
        )

    def _token_from_refresh_hook(self) -> str:
        """exchangelib's refresh() hook, for apps that renew tokens themselves."""
        wrong_audience = self._audience_noted
        self.refresh(session=None)
        value = self._supplied_token()
        if value is not None:
            return value
        if wrong_audience and not self._refresh_token:
            reason = (
                "the access_token is not for Microsoft Graph (an EWS token?) and there is no refresh_token "
                "to get one"
            )
            hint = (
                "get the token with scope https://graph.microsoft.com/.default, or include its "
                "'refresh_token' (with client_id) in access_token= so ewsgraph can get a Graph token."
            )
        elif self._refresh_token and not self.client_id:
            reason = "the access_token has expired, and renewing it with the refresh token needs client_id"
            hint = "pass client_id= (and client_secret= for a confidential app registration)."
        else:
            reason = self._no_token_reason()
            hint = self._no_token_hint()
        raise AuthenticationError(
            f"No usable Microsoft Graph token for {type(self).__name__} (client_id {self.client_id!r}): "
            f"{reason}.",
            code="no_token",
            hint=hint,
        )

    def _no_token_reason(self) -> str:
        if self._access_token is None:
            return "there is no access token, refresh token or authorization code"
        return "the access_token has expired or was refused, and there is no refresh_token"

    def _no_token_hint(self) -> str:
        return (
            "pass authorization_code= (with redirect_uri=) or an access_token dict with a 'refresh_token', "
            "or override refresh() to set a new access_token."
        )

    def _check_scopes(self, token: str) -> None:
        """Log once when a user token carries no mail permission (consent missing)."""
        if self._scopes_checked:
            return
        try:
            payload = decode_payload(token)
        except ValueError:
            return
        self._scopes_checked = True
        scopes = str(payload.get("scp") or "").split()
        if not any(s.startswith(("Mail.", "Calendars.")) for s in scopes):
            log.warning(
                "The Microsoft Graph token for client_id %s has no mail or calendar permission (scp: %s), "
                "so Graph will answer 403. Fix: add the delegated Microsoft Graph permissions Mail.ReadWrite "
                "and Mail.Send (Calendars.ReadWrite for calendars) to the app registration, with consent.",
                self.client_id,
                " ".join(scopes) or "empty",
            )


def _ok(result: Any) -> bool:
    return isinstance(result, dict) and "error" not in result and bool(result.get("access_token"))


class OAuth2AuthorizationCodeCredentials(_DelegatedCredentials):
    """exchangelib's authorization code credentials, on Microsoft Graph. Three ways to use it:

        # 1. redeem a code from the authorization request (once), then renew with the refresh token
        OAuth2AuthorizationCodeCredentials(code, client_id=cid, client_secret=secret, tenant_id=tid,
                                           redirect_uri="https://app.example.com/callback")
        # 2. a token dict got elsewhere; with its refresh_token, renewed as needed
        OAuth2AuthorizationCodeCredentials(client_id=cid, client_secret=secret, access_token=token)
        # 3. only an access token, used until it expires (override refresh() to set a new one)
        OAuth2AuthorizationCodeCredentials(access_token={"access_token": jwt, "expires_at": ts})

    The token dict may also hold only a refresh_token. client_secret is needed when the app
    registration is confidential (it has secrets and does not allow public client flows).
    """

    _needs_grant = True  # a code or a token is required (O365InteractiveCredentials signs in itself)

    def __init__(
        self,
        authorization_code: str | None = None,
        *,
        client_id: str | None = None,
        client_secret: str | None = None,
        tenant_id: str | None = None,
        identity: Any = None,
        access_token: dict[str, Any] | None = None,
        redirect_uri: str | None = None,
    ):
        _check_text(authorization_code, "authorization_code")
        _check_text(redirect_uri, "redirect_uri")
        if authorization_code is not None and client_id is None:
            raise ValueError(
                "client_id is required to redeem authorization_code: pass the 'Application (client) ID' "
                "of the app registration the code was issued to"
            )
        overridden = type(self).refresh is not BaseOAuth2Credentials.refresh
        if authorization_code is None and access_token is None and not overridden and self._needs_grant:
            raise ValueError(
                "OAuth2AuthorizationCodeCredentials needs authorization_code (with client_id and "
                "redirect_uri) or access_token (a token dict, ideally with its refresh_token). Example: "
                "OAuth2AuthorizationCodeCredentials(code, client_id=cid, client_secret=secret, "
                "tenant_id=tid, redirect_uri='https://app.example.com/callback')."
            )
        super().__init__(client_id, client_secret, tenant_id, identity, access_token)
        self.authorization_code = authorization_code
        self.redirect_uri = redirect_uri

    @property
    def scope(self) -> list[str]:
        return [GRAPH_SCOPE, "offline_access"]

    def _has_new_grant(self) -> bool:
        return self.authorization_code is not None

    def _sign_in(self) -> dict[str, Any] | None:
        code = self.authorization_code
        if code is None:
            return None
        self.authorization_code = None  # a code works once (exchangelib clears it too)
        with warnings.catch_warnings():
            # MSAL prefers its own auth code flow; this code comes from the app's own request.
            warnings.filterwarnings(
                "ignore", message=".*acquire_token_by_auth_code_flow", category=DeprecationWarning
            )
            return self._call(
                lambda app: app.acquire_token_by_authorization_code(
                    code, scopes=_MSAL_SCOPES, redirect_uri=self.redirect_uri
                )
            )

    def __repr__(self) -> str:
        return self.__class__.__name__ + repr(
            (self.client_id, "[client_secret]", "[authorization_code]", "[access_token]")
        )

    def __str__(self) -> str:
        credential = (
            "[access_token]"
            if self.access_token is not None
            else ("[authorization_code]" if self.authorization_code is not None else None)
        )
        description = " ".join(filter(None, [self.client_id, credential]))
        return description or "[underspecified credentials]"


class OAuth2LegacyCredentials(_DelegatedCredentials):
    """exchangelib's password credentials (OAuth 2.0 resource owner password flow), on Graph::

        OAuth2LegacyCredentials(username="user@contoso.com", password=pw, client_id=cid,
                                client_secret=secret, tenant_id="contoso.onmicrosoft.com")

    Microsoft discourages this flow: it cannot do MFA, so Entra ID refuses it for accounts that must
    use MFA (AADSTS50076), and an account with a federated password (AD FS) may not work. The error
    then names the interactive sign-in instead. After the first token, ewsgraph renews with the
    refresh token and sends the password again only if that fails. Without client_secret the app
    registration must allow public client flows (MSAL then warns that the flow is deprecated).
    """

    def __init__(self, username: str, password: str, **kwargs: Any):
        _check_text(username, "username")
        _check_text(password, "password")
        if not username or not password:
            raise ValueError("OAuth2LegacyCredentials needs username and password")
        kwargs.setdefault("client_id", None)
        if kwargs["client_id"] is None:
            raise ValueError(
                "client_id is required: pass the 'Application (client) ID' of the app registration"
            )
        super().__init__(**kwargs)
        self.username = username
        self.password = password

    def _sign_in(self) -> dict[str, Any] | None:
        return self._call(
            lambda app: app.acquire_token_by_username_password(
                self.username, self.password, scopes=_MSAL_SCOPES
            )
        )

    @property
    def scope(self) -> list[str]:
        return [GRAPH_SCOPE]


class O365InteractiveCredentials(OAuth2AuthorizationCodeCredentials):
    """exchangelib's interactive sign-in, on Graph: creating the object opens a browser window where the
    user signs in (with MFA, consent and Conditional Access steps as needed), through MSAL.

    The app registration needs http://localhost as a redirect URI under 'Mobile and desktop
    applications' (MSAL listens on a free local port). tenant_id (keyword, an ewsgraph extension) is
    needed for a single-tenant app registration. The token is renewed with the refresh token; when that
    stops working (90 days unused, or revoked), create the object again.
    """

    AUTHORITY = f"{AUTHORITY_HOST}/organizations"
    SCOPE = list(_MSAL_SCOPES)
    _needs_grant = False

    def __init__(self, client_id: str, username: str, *, tenant_id: str | None = None):
        if not client_id:
            raise ValueError("client_id is required: the 'Application (client) ID' of the app registration")
        super().__init__(client_id=client_id, tenant_id=tenant_id)
        self.username = username
        print("A local browser window will be open for you to sign in. CTRL+C to cancel.")
        with self._lock:
            result = self._call(
                lambda app: app.acquire_token_interactive(
                    list(self.SCOPE), login_hint=username,
                    success_template=SIGNED_IN_PAGE, error_template=SIGN_IN_FAILED_TEMPLATE,
                )
            )
            self._accept(result)
            signed_in = (result.get("id_token_claims") or {}).get("preferred_username")
        if username and signed_in and signed_in.lower() != username.lower():
            log.warning(
                "Signed in as %s, not %s: ewsgraph works as %s.", signed_in, username, signed_in
            )

    @property
    def authority(self) -> str:
        return f"{AUTHORITY_HOST}/{self.tenant_id}" if self.tenant_id else self.AUTHORITY

    def _new_app(self) -> Any:
        import msal

        return build_msal_app(msal.PublicClientApplication, self, timeout=self.TOKEN_TIMEOUT)

    def _no_token_hint(self) -> str:
        return "create O365InteractiveCredentials (or O365InteractiveConfiguration) again to sign in."
