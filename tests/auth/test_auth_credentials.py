"""Construction rules, exchangelib surface, supplied access tokens."""

from __future__ import annotations

import pickle
import threading
import time

import pytest
from auth_fakes import CLIENT_ID, GUID_TENANT, make_jwt

import ewsgraph.auth
import ewsgraph.auth.token_errors
from ewsgraph import errors
from ewsgraph.auth import (
    AuthenticationError,
    BaseOAuth2Credentials,
    Credentials,
    OAuth2Credentials,
)
from ewsgraph.contracts import GRAPH_SCOPE, TokenProvider


def creds(**kw) -> OAuth2Credentials:
    kw.setdefault("client_secret", "s3cret-value")
    kw.setdefault("tenant_id", GUID_TENANT)
    return OAuth2Credentials(CLIENT_ID, **kw)


# --- basic auth -------------------------------------------------------------------------------


def test_basic_auth_rejected_with_reason_and_replacement():
    with pytest.raises(errors.UnsupportedCredentials) as info:
        Credentials("user@contoso.com", "hunter2")
    err = info.value
    assert "basic auth" in str(err)
    assert "OAuth2Credentials(client_id, client_secret, tenant_id)" in err.replacement
    assert "Mail.ReadWrite" in err.replacement and "admin consent" in err.replacement
    assert "hunter2" not in str(err)
    with pytest.raises(errors.UnsupportedCredentials):
        Credentials(username="DOMAIN\\user", password="x")


# --- construction ------------------------------------------------------------------------------


def test_exchangelib_positional_signature_and_token_provider():
    c = OAuth2Credentials(CLIENT_ID, "s3cret-value", GUID_TENANT, None, None)
    assert (c.client_id, c.client_secret, c.tenant_id, c.identity, c.access_token) == (
        CLIENT_ID, "s3cret-value", GUID_TENANT, None, None)
    assert isinstance(c, TokenProvider)
    assert isinstance(c, BaseOAuth2Credentials)
    assert c.scope == [GRAPH_SCOPE]
    assert c.authority == f"https://login.microsoftonline.com/{GUID_TENANT}"
    assert c.can_acquire


def test_construction_never_touches_msal(fake_msal):
    creds()
    assert fake_msal.apps == []


@pytest.mark.parametrize("tenant", [GUID_TENANT, "contoso.onmicrosoft.com", "contoso.com"])
def test_valid_tenants(tenant):
    assert creds(tenant_id=tenant).tenant_id == tenant


def test_tenant_required_for_client_credentials():
    with pytest.raises(ValueError, match="tenant_id is required"):
        creds(tenant_id=None)


@pytest.mark.parametrize("tenant", ["common", "Organizations", "consumers"])
def test_multi_tenant_aliases_rejected(tenant):
    with pytest.raises(ValueError, match="cannot issue app-only tokens"):
        creds(tenant_id=tenant)


@pytest.mark.parametrize(
    "tenant", [f"https://login.microsoftonline.com/{GUID_TENANT}", "not a tenant", "contoso", "a/b.com"]
)
def test_malformed_tenant_rejected(tenant):
    with pytest.raises(ValueError, match="neither a GUID nor a domain"):
        creds(tenant_id=tenant)


def test_secret_and_certificate_are_exclusive(cert_material):
    cert = {"private_key": cert_material["private_key"], "thumbprint": cert_material["thumbprint"]}
    with pytest.raises(ValueError, match="either client_secret or certificate"):
        creds(certificate=cert)


def test_needs_secret_certificate_or_token():
    with pytest.raises(ValueError, match="needs client_secret or certificate"):
        OAuth2Credentials(CLIENT_ID, tenant_id=GUID_TENANT)


def test_empty_secret_is_a_clear_error():
    with pytest.raises(ValueError, match="client_secret is empty"):
        creds(client_secret="")
    with pytest.raises(ValueError, match="client_id is empty"):
        OAuth2Credentials("  ", "s", GUID_TENANT)


def test_client_id_required_with_secret():
    with pytest.raises(ValueError, match="client_id is required"):
        OAuth2Credentials(None, "s", GUID_TENANT)


def test_msal_style_dict_as_secret_points_to_certificate():
    with pytest.raises(TypeError, match="certificate="):
        creds(client_secret={"private_key": "x", "thumbprint": "y"})


def test_access_token_must_be_a_token_dict():
    with pytest.raises(TypeError):
        OAuth2Credentials(CLIENT_ID, access_token="eyJ...")
    with pytest.raises(ValueError, match="no 'access_token'"):
        OAuth2Credentials(CLIENT_ID, access_token={"expires_in": 3600})


def test_repr_and_str_hide_secrets():
    c = creds(client_secret="very-secret")
    assert "very-secret" not in repr(c) and "very-secret" not in str(c)
    assert repr(c) == f"OAuth2Credentials({CLIENT_ID!r}, '********')"
    assert str(c) == CLIENT_ID


def test_pickle_round_trip(fake_msal):
    c = creds()
    c.get_token()
    clone = pickle.loads(pickle.dumps(c))
    assert clone.client_secret == "s3cret-value" and clone.tenant_id == GUID_TENANT
    assert clone.get_token()  # builds its own MSAL app
    assert len(fake_msal.apps) == 2


# --- supplied access_token ---------------------------------------------------------------------


def test_supplied_token_used_until_it_expires(fake_msal):
    c = creds(access_token={"access_token": "supplied", "expires_at": time.time() + 3600})
    assert c.get_token() == "supplied"
    assert fake_msal.idp_calls == 0
    c.access_token = {"access_token": "old", "expires_at": time.time() + 10}  # inside EXPIRY_MARGIN
    token = c.get_token()
    assert token not in ("supplied", "old")
    assert fake_msal.idp_calls == 1


def test_supplied_token_expires_in_and_jwt_exp(fake_msal):
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "a", "expires_in": 3600})
    assert c.get_token() == "a"
    expired_jwt = make_jwt(exp=int(time.time()) - 5)
    c.access_token = {"access_token": expired_jwt}
    with pytest.raises(AuthenticationError) as info:
        c.get_token()
    assert info.value.code == "token_expired"
    live_jwt = make_jwt(exp=int(time.time()) + 3600)
    c.access_token = {"access_token": live_jwt}
    assert c.get_token() == live_jwt


def test_token_without_expiry_is_used_until_rejected():
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "opaque"})
    assert c.get_token() == "opaque"
    with pytest.raises(AuthenticationError) as info:
        c.get_token(force_refresh=True)
    assert info.value.code == "token_rejected"
    assert isinstance(info.value, errors.UnauthorizedError)
    with pytest.raises(AuthenticationError):
        c.get_token()  # a rejected token is not handed out again


def test_force_refresh_rejects_supplied_token_and_falls_back_to_msal(fake_msal):
    c = creds(access_token={"access_token": "supplied", "expires_in": 3600})
    assert c.get_token() == "supplied"
    fresh = c.get_token(force_refresh=True)
    assert fresh != "supplied" and fake_msal.idp_calls == 1
    assert c.get_token() == fresh  # MSAL cache from now on
    c.access_token = {"access_token": "new-supplied", "expires_in": 3600}  # caller sets a new one
    assert c.get_token() == "new-supplied"


def test_refresh_hook_can_supply_a_new_token():
    class AppRefreshed(OAuth2Credentials):
        def refresh(self, session=None):
            self.access_token = {"access_token": "from-hook", "expires_in": 3600}

    c = AppRefreshed(CLIENT_ID, access_token={"access_token": "first", "expires_in": 3600})
    assert c.get_token() == "first"
    assert c.get_token(force_refresh=True) == "from-hook"


def test_burst_of_401s_on_supplied_token_fetches_once(fake_msal):
    c = creds(access_token={"access_token": "supplied", "expires_in": 3600})
    assert c.get_token() == "supplied"
    fake_msal.idp_delay = 0.02
    barrier = threading.Barrier(8)
    results: list = []

    def worker() -> None:
        barrier.wait()
        results.append(c.get_token(force_refresh=True, rejected_token="supplied"))

    threads = [threading.Thread(target=worker) for _ in range(8)]
    for t in threads:
        t.start()
    for t in threads:
        t.join(timeout=10)
    assert len(results) == 8 and len(set(results)) == 1 and results[0] != "supplied"
    assert fake_msal.idp_calls == 1
    c.access_token = {"access_token": "supplied", "expires_in": 3600}  # the same string set again
    assert c.get_token() == results[0]  # a rejected supplied token is never handed out again


def test_rejected_token_spares_a_supplied_token_set_after_it(fake_msal):
    c = creds(access_token={"access_token": "first", "expires_in": 3600})
    c.access_token = {"access_token": "second", "expires_in": 3600}  # set by another thread
    assert c.get_token(force_refresh=True, rejected_token="first") == "second"
    assert fake_msal.idp_calls == 0
    fresh = c.get_token(force_refresh=True, rejected_token="second")
    assert fresh != "second" and fake_msal.idp_calls == 1


def test_refresh_hook_runs_once_per_rejected_token():
    class Hooked(OAuth2Credentials):
        calls = 0

        def refresh(self, session=None):
            type(self).calls += 1
            self.access_token = {"access_token": f"hook-{self.calls}", "expires_in": 3600}

    c = Hooked(CLIENT_ID, access_token={"access_token": "first", "expires_in": 3600})
    assert c.get_token(force_refresh=True, rejected_token="first") == "hook-1"
    assert c.get_token(force_refresh=True, rejected_token="first") == "hook-1"  # late 401: no hook
    assert Hooked.calls == 1
    assert c.get_token(force_refresh=True, rejected_token="hook-1") == "hook-2"  # fresh one refused
    assert Hooked.calls == 2
    assert c.get_token(force_refresh=True) == "hook-3"  # no rejected_token: always refreshes
    assert Hooked.calls == 3


def test_refresh_hook_returning_a_rejected_token_is_refused():
    class Stubborn(OAuth2Credentials):
        def refresh(self, session=None):
            self.access_token = {"access_token": "same", "expires_in": 3600}

    c = Stubborn(CLIENT_ID, access_token={"access_token": "same", "expires_in": 3600})
    with pytest.raises(errors.AuthenticationError) as info:
        c.get_token(force_refresh=True, rejected_token="same")
    assert info.value.code == "token_rejected"


def test_every_rejected_supplied_token_stays_rejected():
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "one"})
    with pytest.raises(AuthenticationError):
        c.get_token(force_refresh=True)
    c.access_token = {"access_token": "two"}
    with pytest.raises(AuthenticationError):
        c.get_token(force_refresh=True)
    c.access_token = {"access_token": "one"}  # an older rejected token, set again
    with pytest.raises(AuthenticationError) as info:
        c.get_token()
    assert info.value.code == "token_rejected"


def test_supplied_token_refused_while_expiring_counts_as_rejected():
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "s", "expires_at": time.time() + 3600})
    assert c.get_token() == "s"
    c.access_token = {"access_token": "s", "expires_at": time.time() + 5}  # now inside EXPIRY_MARGIN
    with pytest.raises(AuthenticationError) as info:
        c.get_token(force_refresh=True, rejected_token="s")
    assert info.value.code == "token_rejected"


def test_authentication_error_is_the_errors_module_class():
    assert ewsgraph.auth.AuthenticationError is errors.AuthenticationError
    assert ewsgraph.auth.token_errors.AuthenticationError is errors.AuthenticationError
    assert "AuthenticationError" in ewsgraph.auth.__all__
    err = ewsgraph.auth.error_from_msal({"error": "invalid_client"}, client_id=CLIENT_ID, tenant_id=None)
    assert type(err) is errors.AuthenticationError
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "x"})
    c.access_token = None
    with pytest.raises(errors.AuthenticationError) as info:
        c.get_token()
    assert type(info.value) is errors.AuthenticationError and info.value.code == "no_token"
    assert str(info.value) == (
        f"No usable Microsoft Graph token for client_id {CLIENT_ID!r}: they have no access_token, "
        "and these credentials have no client_secret or certificate to get a new one."
    )


def test_on_token_auto_refreshed_sets_token():
    c = OAuth2Credentials(CLIENT_ID, access_token={"access_token": "a", "expires_in": 3600})
    c.on_token_auto_refreshed({"access_token": "b", "expires_in": 3600})
    assert c.get_token() == "b"
