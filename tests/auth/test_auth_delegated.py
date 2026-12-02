"""Delegated sign-in (ewsgraph.auth.delegated): authorization code, password and interactive, offline."""

from __future__ import annotations

import logging
import pickle
import time
from typing import Any

import msal
import pytest
from auth_fakes import CLIENT_ID, GUID_TENANT, make_jwt

import ewsgraph
from ewsgraph import DELEGATE, OAUTH2, Account, Configuration, Message
from ewsgraph.auth import (
    AuthenticationError,
    O365InteractiveCredentials,
    OAuth2AuthorizationCodeCredentials,
    OAuth2LegacyCredentials,
)
from ewsgraph.auth._pages import SIGN_IN_FAILED_TEMPLATE, SIGNED_IN_PAGE, sign_in_failed_page
from ewsgraph.contracts import GRAPH_SCOPE, TokenProvider
from ewsgraph.errors import MissingPermission
from ewsgraph.testing import MockTransport

USER = "adele@contoso.com"
REDIRECT = "http://localhost:8400/callback"
EWS_AUD = "https://outlook.office365.com"


def graph_jwt(n: int, scp: str = "Mail.ReadWrite Mail.Send User.Read", **claims: Any) -> str:
    claims.setdefault("aud", "https://graph.microsoft.com")
    claims.setdefault("exp", int(time.time()) + 3600)
    return make_jwt(n=n, scp=scp, upn=USER, tid=GUID_TENANT, **claims)


class FakeUserApp:
    """msal.ConfidentialClientApplication / PublicClientApplication for user flows. Every token request
    is recorded in fake.calls as (method, details) and answered from fake.script, else with a token."""

    def __init__(self, fake: FakeUserMsal, kind: str, client_id, client_credential=None, authority=None,
                 **kwargs) -> None:
        self.fake, self.kind, self.client_id = fake, kind, client_id
        self.client_credential, self.authority, self.kwargs = client_credential, authority, kwargs

    def _answer(self, method: str, **details: Any) -> dict:
        self.fake.calls.append((method, details))
        if self.fake.script:
            answer = self.fake.script.pop(0)
            if isinstance(answer, BaseException):
                raise answer
            return dict(answer)
        n = len(self.fake.calls)
        return {
            "access_token": graph_jwt(n),
            "refresh_token": f"rt-{n}",
            "token_type": "Bearer",
            "expires_in": self.fake.expires_in,
            "scope": "Mail.ReadWrite Mail.Send User.Read profile openid",
            "id_token_claims": {"preferred_username": self.fake.signed_in},
        }

    def acquire_token_by_authorization_code(self, code, scopes, redirect_uri=None, **kwargs):
        return self._answer("code", code=code, scopes=scopes, redirect_uri=redirect_uri)

    def acquire_token_by_refresh_token(self, refresh_token, scopes, **kwargs):
        return self._answer("refresh", refresh_token=refresh_token, scopes=scopes)

    def acquire_token_by_username_password(self, username, password, scopes, **kwargs):
        return self._answer("password", username=username, password=password, scopes=scopes)

    def acquire_token_interactive(self, scopes, login_hint=None, **kwargs):
        self.fake.interactive_options = kwargs
        return self._answer("interactive", scopes=scopes, login_hint=login_hint)


class FakeUserMsal:
    def __init__(self) -> None:
        self.apps: list[FakeUserApp] = []
        self.calls: list[tuple[str, dict]] = []
        self.script: list[Any] = []
        self.expires_in = 3600
        self.signed_in = USER
        self.interactive_options: dict = {}

    def factory(self, kind: str):
        def build(client_id, client_credential=None, authority=None, **kwargs):
            app = FakeUserApp(self, kind, client_id, client_credential, authority, **kwargs)
            self.apps.append(app)
            return app

        return build

    def methods(self) -> list[str]:
        return [method for method, _ in self.calls]


@pytest.fixture
def fake(monkeypatch) -> FakeUserMsal:
    fake = FakeUserMsal()
    monkeypatch.setattr(msal, "ConfidentialClientApplication", fake.factory("confidential"))
    monkeypatch.setattr(msal, "PublicClientApplication", fake.factory("public"))
    return fake


def code_creds(**kw: Any) -> OAuth2AuthorizationCodeCredentials:
    kw.setdefault("client_id", CLIENT_ID)
    kw.setdefault("client_secret", "s3cret-value")
    kw.setdefault("tenant_id", GUID_TENANT)
    kw.setdefault("redirect_uri", REDIRECT)
    return OAuth2AuthorizationCodeCredentials("the-code", **kw)


def expire(credentials) -> None:
    """Make every token the credentials hold count as expired."""
    if credentials._issued:
        credentials._issued = (credentials._issued[0], time.time())
    credentials._supplied_expires_at = time.time()


# --- authorization code ----------------------------------------------------------------------------


def test_code_is_redeemed_once_then_the_token_is_cached(fake):
    seen = []

    class Storing(OAuth2AuthorizationCodeCredentials):
        def on_token_auto_refreshed(self, access_token):
            seen.append(access_token)
            super().on_token_auto_refreshed(access_token)

    c = Storing("the-code", client_id=CLIENT_ID, client_secret="s3cret-value", tenant_id=GUID_TENANT,
                redirect_uri=REDIRECT)
    assert isinstance(c, TokenProvider) and c.delegated
    token = c.get_token()
    assert c.get_token() == token
    assert fake.calls == [("code", {"code": "the-code", "scopes": [GRAPH_SCOPE], "redirect_uri": REDIRECT})]
    app = fake.apps[0]
    assert (app.kind, app.client_id, app.client_credential) == ("confidential", CLIENT_ID, "s3cret-value")
    assert app.authority == f"https://login.microsoftonline.com/{GUID_TENANT}"
    assert c.authorization_code is None  # a code works once, as in exchangelib
    [stored] = seen
    assert stored["access_token"] == token and stored["refresh_token"] == "rt-1"
    assert stored["token_type"] == "Bearer" and stored["expires_in"] == 3600
    assert stored["expires_at"] == pytest.approx(time.time() + 3600, abs=5)
    assert "Mail.Send" in stored["scope"]
    assert c.access_token is stored


def test_expired_token_is_renewed_with_the_newest_refresh_token(fake):
    c = code_creds()
    first = c.get_token()
    expire(c)
    second = c.get_token()
    expire(c)
    c.get_token()
    assert second != first
    assert fake.methods() == ["code", "refresh", "refresh"]
    assert [d["refresh_token"] for m, d in fake.calls if m == "refresh"] == ["rt-1", "rt-2"]
    assert fake.calls[1][1]["scopes"] == [GRAPH_SCOPE]


def test_refused_token_is_replaced_once_for_a_burst_of_401s(fake):
    c = code_creds()
    token = c.get_token()
    new = c.get_token(force_refresh=True, rejected_token=token)
    assert new != token
    assert c.get_token(force_refresh=True, rejected_token=token) == new  # another caller already renewed
    assert c.get_token(rejected_token=token) == new
    assert fake.methods() == ["code", "refresh"]
    c.get_token(force_refresh=True)  # without rejected_token: always a new token
    assert fake.methods() == ["code", "refresh", "refresh"]


def test_refresh_token_is_kept_when_entra_does_not_rotate_it(fake):
    c = code_creds()
    c.get_token()
    fake.script.append({"access_token": graph_jwt(99), "expires_in": 3600})
    expire(c)
    c.get_token()
    assert c.access_token["refresh_token"] == "rt-1"


def test_token_dict_from_elsewhere_is_used_then_renewed(fake):
    supplied = graph_jwt(0)
    c = OAuth2AuthorizationCodeCredentials(
        client_id=CLIENT_ID, client_secret="s3cret-value",
        access_token={
            "access_token": supplied, "refresh_token": "saved-rt", "expires_at": time.time() + 3600
        },
    )
    assert c.get_token() == supplied and fake.calls == []
    expire(c)
    c.get_token()
    assert fake.calls == [("refresh", {"refresh_token": "saved-rt", "scopes": [GRAPH_SCOPE]})]
    assert fake.apps[0].authority == "https://login.microsoftonline.com/common"  # exchangelib's default


def test_a_refresh_token_alone_is_enough(fake):
    c = OAuth2AuthorizationCodeCredentials(client_id=CLIENT_ID, access_token={"refresh_token": "saved-rt"})
    c.get_token()
    assert fake.methods() == ["refresh"]
    assert fake.apps[0].kind == "public"  # no client_secret: a public client app registration


def test_an_exchangelib_ews_token_is_swapped_for_a_graph_token(fake, caplog):
    ews = make_jwt(aud=EWS_AUD, scp="EWS.AccessAsUser.All", exp=int(time.time()) + 3600)
    c = OAuth2AuthorizationCodeCredentials(
        client_id=CLIENT_ID, client_secret="s3cret-value",
        access_token={"access_token": ews, "refresh_token": "ews-rt", "expires_in": 3600},
    )
    with caplog.at_level(logging.INFO, logger="ewsgraph.auth"):
        token = c.get_token()
    assert token != ews
    assert fake.calls == [("refresh", {"refresh_token": "ews-rt", "scopes": [GRAPH_SCOPE]})]
    assert "is for https://outlook.office365.com, not Microsoft Graph" in caplog.text


def test_an_ews_token_without_refresh_token_explains(fake):
    ews = make_jwt(aud=EWS_AUD, exp=int(time.time()) + 3600)
    c = OAuth2AuthorizationCodeCredentials(access_token={"access_token": ews})
    with pytest.raises(AuthenticationError, match="not for Microsoft Graph") as info:
        c.get_token()
    assert "https://graph.microsoft.com/.default" in info.value.hint
    assert fake.calls == []


def test_only_an_access_token_is_used_until_it_expires(fake):
    supplied = graph_jwt(0, exp=int(time.time()) + 3600)
    c = OAuth2AuthorizationCodeCredentials(access_token={"access_token": supplied})
    assert c.get_token() == supplied
    expire(c)
    with pytest.raises(AuthenticationError, match="expired or was refused, and there is no refresh_token"):
        c.get_token()
    assert fake.calls == []


def test_refresh_hook_sets_a_new_token(fake):
    fresh = graph_jwt(7)

    class SelfRenewing(OAuth2AuthorizationCodeCredentials):
        def refresh(self, session=None):
            self.access_token = {"access_token": fresh, "expires_in": 3600}

    c = SelfRenewing()  # allowed: refresh() supplies the tokens
    assert c.get_token() == fresh
    assert fake.calls == []


def test_refresh_token_without_client_id_says_so(fake):
    c = OAuth2AuthorizationCodeCredentials(
        access_token={"access_token": graph_jwt(0, exp=int(time.time()) - 10), "refresh_token": "rt"}
    )
    with pytest.raises(AuthenticationError, match="needs client_id"):
        c.get_token()


def test_refused_refresh_token_raises_with_the_delegated_fix(fake):
    c = OAuth2AuthorizationCodeCredentials(client_id=CLIENT_ID, access_token={"refresh_token": "old"})
    fake.script.append({
        "error": "invalid_grant", "error_codes": [700082],
        "error_description": "AADSTS700082: The refresh token has expired due to inactivity. Trace ID: x",
    })
    with pytest.raises(AuthenticationError) as info:
        c.get_token()
    err = info.value
    assert err.aadsts == 700082 and err.code == "invalid_grant"
    assert "90 days" in err.hint and "sign in again" in err.hint
    assert "old" not in str(err)


@pytest.mark.parametrize("aadsts,text", [
    (54005, "a code works once"),
    (50011, "redirect_uri="),
    (65001, "*delegated* permissions"),
    (50194, "pass tenant_id="),
    (7000218, "client_secret="),
])
def test_code_errors_name_the_fix(fake, aadsts, text):
    fake.script.append({"error": "invalid_grant", "error_codes": [aadsts],
                        "error_description": f"AADSTS{aadsts}: something"})
    with pytest.raises(AuthenticationError) as info:
        code_creds().get_token()
    assert text in str(info.value)


def test_unreachable_entra_is_a_transport_error(fake):
    fake.script.append(ConnectionError("no route"))
    with pytest.raises(ewsgraph.errors.TransportError, match="Could not reach Microsoft Entra ID"):
        code_creds().get_token()


def test_token_without_mail_scopes_logs_a_warning(fake, caplog):
    fake.script.append({"access_token": graph_jwt(1, scp="User.Read openid"), "expires_in": 3600})
    with caplog.at_level(logging.WARNING, logger="ewsgraph.auth"):
        code_creds().get_token()
    assert "no mail or calendar permission (scp: User.Read openid)" in caplog.text


def test_construction_rules():
    with pytest.raises(ValueError, match="needs authorization_code .* or access_token"):
        OAuth2AuthorizationCodeCredentials()
    with pytest.raises(ValueError, match="client_id is required to redeem"):
        OAuth2AuthorizationCodeCredentials("code")
    with pytest.raises(ValueError, match="neither an 'access_token' nor a 'refresh_token'"):
        OAuth2AuthorizationCodeCredentials(access_token={"expires_in": 5})
    with pytest.raises(TypeError):
        OAuth2AuthorizationCodeCredentials(access_token="jwt")
    with pytest.raises(TypeError):  # exchangelib: only authorization_code is positional
        OAuth2AuthorizationCodeCredentials("code", CLIENT_ID)
    with pytest.raises(TypeError):
        OAuth2AuthorizationCodeCredentials(bogus=1)
    with pytest.raises(ValueError, match="client_secret is empty"):
        OAuth2AuthorizationCodeCredentials("code", client_id=CLIENT_ID, client_secret="")


def test_str_and_repr_match_exchangelib():
    exchangelib = pytest.importorskip("exchangelib")
    token = {"access_token": "x"}
    for args, kwargs in (
        (("c",), {"client_id": CLIENT_ID}),
        ((), {"client_id": CLIENT_ID, "access_token": token}),
        ((), {"access_token": token}),
        (("c",), {"client_id": CLIENT_ID, "access_token": token}),
    ):
        ours = OAuth2AuthorizationCodeCredentials(*args, client_secret="s", **kwargs)
        theirs = exchangelib.OAuth2AuthorizationCodeCredentials(*args, client_secret="s", **kwargs)
        assert (str(ours), repr(ours)) == (str(theirs), repr(theirs))
    ours = OAuth2LegacyCredentials(USER, "pw", client_id=CLIENT_ID, client_secret="s")
    theirs = exchangelib.OAuth2LegacyCredentials(USER, "pw", client_id=CLIENT_ID, client_secret="s")
    assert (str(ours), repr(ours)) == (str(theirs), repr(theirs))
    assert ours.scope == [GRAPH_SCOPE]
    assert code_creds().scope == [GRAPH_SCOPE, "offline_access"]


def test_pickles_without_the_msal_app(fake):
    c = code_creds()
    c.get_token()
    copy = pickle.loads(pickle.dumps(c))
    assert copy._app is None
    expire(copy)
    copy.get_token()
    assert fake.methods() == ["code", "refresh"]


# --- password (OAuth2LegacyCredentials) ------------------------------------------------------------


def test_password_flow_signs_in_once_then_uses_the_refresh_token(fake):
    c = OAuth2LegacyCredentials(USER, "pa55word", client_id=CLIENT_ID, client_secret="s",
                                tenant_id=GUID_TENANT)
    c.get_token()
    expire(c)
    c.get_token()
    assert fake.methods() == ["password", "refresh"]
    assert fake.calls[0][1] == {"username": USER, "password": "pa55word", "scopes": [GRAPH_SCOPE]}
    assert "pa55word" not in repr(c) and "pa55word" not in str(c)


def test_password_flow_signs_in_again_when_the_refresh_token_is_refused(fake):
    c = OAuth2LegacyCredentials(USER, "pa55word", client_id=CLIENT_ID)
    c.get_token()
    expire(c)
    fake.script.append({"error": "invalid_grant", "error_codes": [50173], "error_description": "AADSTS50173"})
    c.get_token()
    assert fake.methods() == ["password", "refresh", "password"]


def test_mfa_account_names_the_interactive_sign_in(fake):
    fake.script.append({
        "error": "invalid_grant", "error_codes": [50076],
        "error_description": "AADSTS50076: Due to a configuration change made by your administrator, ... "
        "you must use multi-factor authentication. Trace ID: t Correlation ID: c Timestamp: now",
    })
    c = OAuth2LegacyCredentials(USER, "pa55word", client_id=CLIENT_ID, tenant_id=GUID_TENANT)
    with pytest.raises(AuthenticationError) as info:
        c.get_token()
    text = str(info.value)
    assert f"user {USER!r}" in text and "AADSTS50076" in text
    assert "O365InteractiveConfiguration" in text and "pa55word" not in text


def test_password_flow_construction():
    with pytest.raises(ValueError, match="client_id is required"):
        OAuth2LegacyCredentials(USER, "pw")
    with pytest.raises(ValueError, match="needs username and password"):
        OAuth2LegacyCredentials(USER, None, client_id=CLIENT_ID)
    with pytest.raises(TypeError):
        OAuth2LegacyCredentials(USER, "pw", client_id=CLIENT_ID, bogus=1)


# --- interactive (O365InteractiveCredentials / O365InteractiveConfiguration) -------------------


def test_interactive_sign_in_happens_on_creation_and_renews_with_the_refresh_token(fake, capsys):
    c = O365InteractiveCredentials(CLIENT_ID, USER)
    printed = capsys.readouterr().out
    assert "A local browser window will be open for you to sign in. CTRL+C to cancel." in printed
    assert fake.calls == [("interactive", {"scopes": [GRAPH_SCOPE], "login_hint": USER})]
    app = fake.apps[0]
    assert (app.kind, app.authority) == ("public", "https://login.microsoftonline.com/organizations")
    assert isinstance(c, OAuth2AuthorizationCodeCredentials)  # as in exchangelib
    token = c.get_token()
    expire(c)
    assert c.get_token() != token
    assert fake.methods() == ["interactive", "refresh"]


def test_interactive_sign_in_shows_ewsgraphs_page_not_msals_plain_text(fake):
    O365InteractiveCredentials(CLIENT_ID, USER)
    assert fake.interactive_options == {
        "success_template": SIGNED_IN_PAGE, "error_template": SIGN_IN_FAILED_TEMPLATE,
    }


def test_msals_listener_serves_the_signed_in_page():
    """MSAL's own local listener (what acquire_token_interactive runs) with ewsgraph's page."""
    import threading
    import urllib.request

    from msal.oauth2cli.authcode import AuthCodeReceiver

    with AuthCodeReceiver(port=0) as receiver:
        got = {}
        waiter = threading.Thread(target=lambda: got.update(receiver.get_auth_response(
            timeout=10, state="st4te", success_template=SIGNED_IN_PAGE,
            error_template=SIGN_IN_FAILED_TEMPLATE,
        )))
        waiter.start()
        answer = urllib.request.urlopen(  # what Entra ID's form_post does
            f"http://127.0.0.1:{receiver.get_port()}/", data=b"code=the-code&state=st4te", timeout=5
        )
        waiter.join(10)
    page = answer.read().decode()
    assert got["code"] == "the-code"
    assert answer.headers.get_content_type() == "text/html"
    assert "<title>Signed in</title>" in page and "the-code" not in page and "$" not in page


def test_sign_in_failed_page_escapes_entras_text():
    page = sign_in_failed_page("access_denied", "AADSTS65004: <script>alert(1)</script> declined")
    assert "<title>Sign-in failed</title>" in page and "access_denied" in page
    assert "<script>alert" not in page and "&lt;script&gt;" in page
    assert "$error" not in page
    assert SIGNED_IN_PAGE.startswith("<") and SIGN_IN_FAILED_TEMPLATE.startswith("<")  # MSAL: HTML


def test_interactive_configuration_with_a_tenant(fake):
    config = ewsgraph.O365InteractiveConfiguration(CLIENT_ID, USER, tenant_id=GUID_TENANT)
    assert isinstance(config, Configuration)
    assert (config.server, config.auth_type) == ("outlook.office365.com", OAUTH2)
    assert isinstance(config.credentials, O365InteractiveCredentials)
    assert fake.apps[0].authority == f"https://login.microsoftonline.com/{GUID_TENANT}"


def test_interactive_sign_in_as_someone_else_warns(fake, caplog):
    fake.signed_in = "other@contoso.com"
    with caplog.at_level(logging.WARNING, logger="ewsgraph.auth"):
        O365InteractiveCredentials(CLIENT_ID, USER)
    assert "Signed in as other@contoso.com, not adele@contoso.com" in caplog.text


def test_cancelled_interactive_sign_in_raises(fake):
    fake.script.append({"error": "access_denied", "error_description": "The user cancelled."})
    with pytest.raises(AuthenticationError, match="cancelled"):
        O365InteractiveCredentials(CLIENT_ID, USER)


def test_interactive_refresh_token_refused_says_create_again(fake):
    c = O365InteractiveCredentials(CLIENT_ID, USER)
    expire(c)
    fake.script.append(
        {"error": "invalid_grant", "error_codes": [700082], "error_description": "AADSTS700082"}
    )
    with pytest.raises(AuthenticationError, match="90 days"):
        c.get_token()
    assert fake.methods() == ["interactive", "refresh"]  # never a second browser window by itself


# --- 403 hints ------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "delegated,text", [(True, "Mail.ReadWrite.Shared"), (False, "RBAC for Applications")]
)
def test_403_hint_matches_the_kind_of_sign_in(fake, delegated, text):
    transport = MockTransport()
    config = Configuration(transport=transport)
    config.credentials = code_creds() if delegated else ewsgraph.OAuth2Credentials(
        CLIENT_ID, "s", GUID_TENANT)
    account = Account(USER, config=config, access_type=DELEGATE)
    item = Message(account=account, folder=account.inbox, id="m1", changekey="ck")
    transport.add(status=403)
    with pytest.raises(MissingPermission) as info:
        item.move(account.trash)
    assert text in info.value.hint
