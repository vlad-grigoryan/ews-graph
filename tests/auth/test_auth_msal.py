"""Token acquisition through a fake msal.ConfidentialClientApplication: cache, refresh, errors, threads."""

from __future__ import annotations

import inspect
import logging
import threading

import pytest
import requests
from auth_fakes import CLIENT_ID, GUID_TENANT, make_jwt

from ewsgraph import errors
from ewsgraph.auth import AuthenticationError, OAuth2Credentials, error_from_msal
from ewsgraph.contracts import GRAPH_SCOPE, TokenProvider


def creds(**kw) -> OAuth2Credentials:
    kw.setdefault("client_secret", "s3cret-value")
    kw.setdefault("tenant_id", GUID_TENANT)
    return OAuth2Credentials(CLIENT_ID, **kw)


# --- MSAL app and cache ------------------------------------------------------------------------


def test_one_msal_app_with_authority_scope_and_secret(fake_msal):
    c = creds()
    c.get_token()
    c.get_token()
    assert len(fake_msal.apps) == 1
    app = fake_msal.apps[0]
    assert app.client_id == CLIENT_ID
    assert app.client_credential == "s3cret-value"
    assert app.authority == f"https://login.microsoftonline.com/{GUID_TENANT}"
    assert app.kwargs.get("timeout")  # never an unbounded wait while holding the lock
    assert list(app.cache) == [(GRAPH_SCOPE,)]


def test_msal_cache_serves_repeat_calls(fake_msal):
    c = creds()
    first = c.get_token()
    assert [c.get_token() for _ in range(5)] == [first] * 5
    assert fake_msal.idp_calls == 1
    assert fake_msal.removals == 0


def test_token_near_expiry_is_renewed_by_msal(fake_msal):
    fake_msal.expires_in = 200  # under msal's 5-minute margin: every call is a cache miss
    c = creds()
    assert c.get_token() != c.get_token()
    assert fake_msal.idp_calls == 2


def test_force_refresh_bypasses_msal_cache(fake_msal):
    c = creds()
    first = c.get_token()
    second = c.get_token(force_refresh=True)
    assert second != first
    assert fake_msal.removals == 1 and fake_msal.idp_calls == 2
    assert c.get_token() == second  # and the new token is cached


def test_force_refresh_without_rejected_token_always_fetches(fake_msal):
    # No time window: the caller did not say which token failed, so every call bypasses the cache.
    c = creds()
    c.get_token()
    tokens = [c.get_token(force_refresh=True) for _ in range(3)]
    assert len(set(tokens)) == 3
    assert fake_msal.idp_calls == 4 and fake_msal.removals == 3
    assert not hasattr(OAuth2Credentials, "REFRESH_DEDUP_SECONDS")


def test_get_token_accepts_rejected_token_like_the_contract():
    ours = inspect.signature(OAuth2Credentials.get_token).parameters
    contract = inspect.signature(TokenProvider.get_token).parameters
    assert list(ours) == list(contract) == ["self", "force_refresh", "rejected_token"]
    assert ours["rejected_token"].default is None and ours["force_refresh"].default is False


def test_rejected_token_refreshes_only_the_cached_token(fake_msal):
    c = creds()
    t1 = c.get_token()
    t2 = c.get_token(force_refresh=True, rejected_token=t1)
    assert t2 != t1 and fake_msal.idp_calls == 2 and fake_msal.removals == 1
    # A late 401 on the old token: someone already refreshed, the cached token is returned.
    assert c.get_token(force_refresh=True, rejected_token=t1) == t2
    assert c.get_token() == t2
    assert fake_msal.idp_calls == 2 and fake_msal.removals == 1
    # The freshly issued token is itself refused (e.g. consent still propagating): new fetch,
    # right away, with no time window in between.
    t3 = c.get_token(force_refresh=True, rejected_token=t2)
    assert t3 not in (t1, t2) and fake_msal.idp_calls == 3 and fake_msal.removals == 2
    assert c.get_token(force_refresh=True, rejected_token=t1) == t3
    assert c.get_token(force_refresh=True, rejected_token=t2) == t3
    assert fake_msal.idp_calls == 3


def test_unknown_rejected_token_returns_cached_token(fake_msal):
    c = creds()
    t1 = c.get_token()
    assert c.get_token(force_refresh=True, rejected_token="some-other-token") == t1
    assert fake_msal.idp_calls == 1 and fake_msal.removals == 0


def test_rejected_token_before_any_fetch_fetches_once(fake_msal):
    c = creds()
    token = c.get_token(force_refresh=True, rejected_token="token-of-an-earlier-process")
    assert token and fake_msal.idp_calls == 1 and fake_msal.removals == 0


def test_rejected_token_is_honoured_without_force_refresh(fake_msal):
    c = creds()
    t1 = c.get_token()
    t2 = c.get_token(rejected_token=t1)
    assert t2 != t1 and fake_msal.idp_calls == 2


def test_failed_fetch_after_rejection_does_not_serve_the_rejected_token(fake_msal):
    c = creds()
    t1 = c.get_token()
    fake_msal.script = [{"error": "temporarily_unavailable", "error_description": "Try again later."}]
    with pytest.raises(AuthenticationError):
        c.get_token(force_refresh=True, rejected_token=t1)
    t2 = c.get_token(force_refresh=True, rejected_token=t1)
    assert t2 != t1 and fake_msal.idp_calls == 3


def test_failed_app_construction_is_retried(fake_msal):
    fake_msal.construct_error = requests.ConnectionError("no route to host")
    c = creds()
    with pytest.raises(errors.TransportError, match="Could not reach Microsoft Entra ID"):
        c.get_token()
    fake_msal.construct_error = None
    assert c.get_token()
    assert len(fake_msal.apps) == 1


# --- certificate credentials reach MSAL ---------------------------------------------------------


def test_certificate_dict_is_passed_to_msal(fake_msal, cert_material):
    c = OAuth2Credentials(
        CLIENT_ID,
        tenant_id=GUID_TENANT,
        certificate={
            "private_key": cert_material["private_key"],
            "thumbprint": cert_material["thumbprint"].lower(),
            "public_certificate": cert_material["public_certificate"],
        },
    )
    assert c.client_secret is None
    c.get_token()
    sent = fake_msal.apps[0].client_credential
    assert sent == {
        "private_key": cert_material["private_key"],
        "thumbprint": cert_material["thumbprint"],
        "public_certificate": cert_material["public_certificate"],
    }


# --- error mapping -----------------------------------------------------------------------------


def _entra_error(error: str, code: int, text: str) -> dict:
    return {
        "error": error,
        "error_description": f"AADSTS{code}: {text} Trace ID: t-1 Correlation ID: c-1 Timestamp: 2026-11-08",
        "error_codes": [code],
        "trace_id": "t-1",
        "correlation_id": "c-1",
    }


@pytest.mark.parametrize(
    "error, code, text, fix",
    [
        ("invalid_client", 7000215, "Invalid client secret provided.", "not its 'Secret ID'"),
        ("invalid_client", 7000222, "The provided client secret keys are expired.", "expired"),
        ("unauthorized_client", 700016, "Application with identifier 'x' was not found.", "Object ID"),
        ("invalid_request", 90002, "Tenant 'x' not found.", "Directory (tenant) ID"),
        ("invalid_client", 7000229, "The client application is missing service principal.", "admin consent"),
        ("invalid_client", 700027, "Client assertion contains an invalid signature.", "thumbprint"),
    ],
)
def test_msal_errors_name_the_code_and_the_fix(fake_msal, error, code, text, fix):
    fake_msal.script = [_entra_error(error, code, text)]
    c = creds()
    with pytest.raises(AuthenticationError) as info:
        c.get_token()
    err = info.value
    message = str(err)
    assert f"{error} (AADSTS{code})" in message
    assert text in message
    assert "Fix:" in message and fix in message
    assert "Trace ID" not in message  # Entra's trailer is kept on .description, not in the message
    assert "s3cret-value" not in message
    assert (err.code, err.aadsts, err.trace_id, err.correlation_id) == (error, code, "t-1", "c-1")
    assert err.request_id == "t-1" and err.status == 401
    assert "Trace ID: t-1" in err.description
    assert isinstance(err, errors.UnauthorizedError) and isinstance(err, errors.EWSError)


def test_unknown_aadsts_falls_back_to_oauth_error_hint():
    err = error_from_msal(
        {"error": "invalid_client", "error_description": "AADSTS999999: Something new."},
        client_id=CLIENT_ID,
        tenant_id=GUID_TENANT,
    )
    assert err.aadsts == 999999
    assert "secret or certificate" in err.hint


def test_error_without_codes_or_result():
    err = error_from_msal({"error": "weird"}, client_id=CLIENT_ID, tenant_id=GUID_TENANT)
    assert err.aadsts is None and "weird." in str(err) and "Fix:" in str(err)
    err = error_from_msal(None, client_id=CLIENT_ID, tenant_id=GUID_TENANT)
    assert err.code == "no_token"


def test_error_result_does_not_poison_later_calls(fake_msal):
    fake_msal.script = [_entra_error("invalid_client", 7000215, "Invalid client secret provided.")]
    c = creds()
    with pytest.raises(AuthenticationError):
        c.get_token()
    assert c.get_token()  # e.g. the admin fixed the secret's propagation


def test_network_error_becomes_transport_error(fake_msal):
    fake_msal.script = [requests.ConnectionError("connection reset")]
    with pytest.raises(errors.TransportError, match="Could not reach Microsoft Entra ID") as info:
        creds().get_token()
    assert not isinstance(info.value, errors.UnauthorizedError)
    assert isinstance(info.value.__cause__, requests.ConnectionError)


def test_unknown_tenant_at_app_construction(fake_msal):
    fake_msal.construct_error = ValueError(
        "Unable to get authority configuration for https://login.microsoftonline.com/nope.example. "
        "Also please double check your tenant name or GUID is correct."
    )
    with pytest.raises(AuthenticationError) as info:
        creds(tenant_id="nope.example").get_token()
    assert info.value.code == "invalid_tenant"
    assert "nope.example" in str(info.value) and "Directory (tenant) ID" in str(info.value)


def test_token_without_roles_logs_missing_consent_once(fake_msal, caplog):
    fake_msal.script = [
        {"access_token": make_jwt(tid=GUID_TENANT, aud="https://graph.microsoft.com"), "expires_in": 3600},
        {"access_token": make_jwt(tid=GUID_TENANT), "expires_in": 3600},
    ]
    c = creds()
    with caplog.at_level(logging.WARNING, logger="ewsgraph.auth"):
        c.get_token()
        c.get_token(force_refresh=True)
    warnings = [r for r in caplog.records if "no application permissions" in r.getMessage()]
    assert len(warnings) == 1
    assert "admin consent" in warnings[0].getMessage()


def test_token_with_roles_logs_nothing(fake_msal, caplog):
    with caplog.at_level(logging.WARNING, logger="ewsgraph.auth"):
        creds().get_token()
    assert caplog.records == []


# --- thread safety -----------------------------------------------------------------------------


def _run_threads(n: int, fn) -> list:
    barrier = threading.Barrier(n)
    results: list = [None] * n
    failures: list = []

    def worker(i: int) -> None:
        try:
            barrier.wait()
            results[i] = fn()
        except BaseException as exc:  # pragma: no cover - reported below
            failures.append(exc)

    threads = [threading.Thread(target=worker, args=(i,)) for i in range(n)]
    for t in threads:
        t.start()
    for t in threads:
        t.join(timeout=10)
    assert not failures, failures
    return results


def test_concurrent_cache_miss_fetches_once(fake_msal):
    fake_msal.idp_delay = 0.05
    c = creds()
    results = _run_threads(16, c.get_token)
    assert len(set(results)) == 1 and results[0]
    assert fake_msal.idp_calls == 1
    assert len(fake_msal.apps) == 1


def test_parallel_401_burst_on_one_token_fetches_once(fake_msal):
    c = creds()
    stale = c.get_token()
    fake_msal.idp_delay = 0.02
    results = _run_threads(8, lambda: c.get_token(force_refresh=True, rejected_token=stale))
    assert len(set(results)) == 1 and results[0] != stale
    assert fake_msal.idp_calls == 2 and fake_msal.removals == 1
    # Then Graph refuses the fresh token as well: the second burst costs exactly one more fetch.
    fresh = results[0]
    again = _run_threads(8, lambda: c.get_token(force_refresh=True, rejected_token=fresh))
    assert len(set(again)) == 1 and again[0] not in (stale, fresh)
    assert fake_msal.idp_calls == 3 and fake_msal.removals == 2


def test_parallel_force_refresh_without_rejected_token_fetches_each_time(fake_msal):
    c = creds()
    c.get_token()
    results = _run_threads(4, lambda: c.get_token(force_refresh=True))
    assert len(set(results)) == 4
    assert fake_msal.idp_calls == 5 and fake_msal.removals == 4
