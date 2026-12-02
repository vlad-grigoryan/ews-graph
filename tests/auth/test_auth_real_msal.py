"""The real msal.ConfidentialClientApplication, offline: its HTTP client is replaced by a fake.

Guards against the FakeMsal double drifting from MSAL: cache use, the force_refresh bypass, the
token request body, certificate assertions and error results all go through MSAL's own code.
"""

from __future__ import annotations

import base64
import functools
import json

import msal
import pytest
import requests
from auth_fakes import CLIENT_ID, GUID_TENANT, make_jwt

from ewsgraph import errors
from ewsgraph.auth import AuthenticationError, OAuth2Credentials, decode_payload

BASE = f"https://login.microsoftonline.com/{GUID_TENANT}"


class _Resp:
    def __init__(self, status: int, body: dict):
        self.status_code = status
        self.text = json.dumps(body)
        self.headers: dict = {}

    def raise_for_status(self) -> None:
        if self.status_code >= 400:
            raise requests.HTTPError(f"HTTP {self.status_code}")


class FakeEntra:
    """Answers MSAL's tenant discovery, instance metadata and token requests."""

    def __init__(self) -> None:
        self.gets: list[str] = []
        self.posts: list[dict] = []
        self.token_replies: list = []
        self.get_error: Exception | None = None

    def get(self, url, params=None, headers=None, **kw):
        self.gets.append(url)
        if self.get_error is not None:
            raise self.get_error
        if "discovery/instance" in url:
            return _Resp(200, {"metadata": [{"aliases": ["login.microsoftonline.com", "login.windows.net"]}]})
        return _Resp(200, {"authorization_endpoint": f"{BASE}/oauth2/v2.0/authorize",
                           "token_endpoint": f"{BASE}/oauth2/v2.0/token",
                           "issuer": f"{BASE}/v2.0"})

    def post(self, url, params=None, data=None, headers=None, **kw):
        assert url == f"{BASE}/oauth2/v2.0/token"
        self.posts.append(dict(data or {}))
        if self.token_replies:
            reply = self.token_replies.pop(0)
            if isinstance(reply, BaseException):
                raise reply
            return _Resp(*reply)
        token = make_jwt(n=len(self.posts), roles=["Mail.ReadWrite"], tid=GUID_TENANT)
        return _Resp(200, {"access_token": token, "token_type": "Bearer", "expires_in": 3599})

    def close(self) -> None:
        pass


@pytest.fixture
def entra(monkeypatch) -> FakeEntra:
    fake = FakeEntra()
    real = msal.ConfidentialClientApplication
    monkeypatch.setattr(msal, "ConfidentialClientApplication", functools.partial(real, http_client=fake))
    return fake


def test_secret_flow_cache_and_force_refresh(entra):
    c = OAuth2Credentials(CLIENT_ID, "s3cret-value", GUID_TENANT)
    first = c.get_token()
    assert c.get_token() == first
    assert len(entra.posts) == 1
    body = entra.posts[0]
    assert body["grant_type"] == "client_credentials"
    assert body["scope"] == "https://graph.microsoft.com/.default"
    assert body["client_id"] == CLIENT_ID and body["client_secret"] == "s3cret-value"

    second = c.get_token(force_refresh=True)
    assert second != first and len(entra.posts) == 2
    assert c.get_token() == second and len(entra.posts) == 2


def test_rejected_token_refresh_through_real_msal(entra):
    c = OAuth2Credentials(CLIENT_ID, "s3cret-value", GUID_TENANT)
    t1 = c.get_token()
    t2 = c.get_token(force_refresh=True, rejected_token=t1)
    assert t2 != t1 and len(entra.posts) == 2
    assert c.get_token(force_refresh=True, rejected_token=t1) == t2  # served from MSAL's cache
    assert len(entra.posts) == 2
    t3 = c.get_token(force_refresh=True, rejected_token=t2)
    assert t3 not in (t1, t2) and len(entra.posts) == 3
    assert c.get_token(force_refresh=True) != t3 and len(entra.posts) == 4


def test_certificate_flow_signs_an_assertion(entra, cert_material):
    c = OAuth2Credentials(
        CLIENT_ID,
        tenant_id=GUID_TENANT,
        certificate={"private_key": cert_material["private_key"],
                     "public_certificate": cert_material["public_certificate"]},
    )
    c.get_token()
    body = entra.posts[0]
    assert "client_secret" not in body
    assert body["client_assertion_type"] == "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
    assertion = body["client_assertion"]
    assertion = assertion.decode() if isinstance(assertion, bytes) else assertion
    header = json.loads(base64.urlsafe_b64decode(assertion.split(".")[0] + "=="))
    x5t = base64.urlsafe_b64encode(bytes.fromhex(cert_material["thumbprint"])).decode().rstrip("=")
    assert header["x5t"].rstrip("=") == x5t  # SHA-1 thumbprint
    assert "x5c" in header  # certificate chain, for Subject Name/Issuer auth
    claims = decode_payload(assertion)
    assert claims["iss"] == claims["sub"] == CLIENT_ID
    assert claims["aud"] == f"{BASE}/oauth2/v2.0/token"


def test_entra_error_reply_is_mapped(entra):
    entra.token_replies = [(401, {
        "error": "invalid_client",
        "error_description": "AADSTS7000215: Invalid client secret provided. Trace ID: t Correlation ID: c",
        "error_codes": [7000215], "trace_id": "t", "correlation_id": "c",
    })]
    with pytest.raises(AuthenticationError) as info:
        OAuth2Credentials(CLIENT_ID, "wrong", GUID_TENANT).get_token()
    assert info.value.aadsts == 7000215 and info.value.code == "invalid_client"
    assert "Secret ID" in str(info.value) and "wrong" not in str(info.value).replace("is wrong", "")


def test_network_errors_become_transport_errors(entra):
    entra.token_replies = [requests.ConnectionError("reset by peer")]
    c = OAuth2Credentials(CLIENT_ID, "s3cret-value", GUID_TENANT)
    with pytest.raises(errors.TransportError, match="Could not reach Microsoft Entra ID"):
        c.get_token()
    c.get_token()
    entra.get_error = requests.ConnectionError("dns failure")  # instance metadata on force_refresh
    with pytest.raises(errors.TransportError):
        c.get_token(force_refresh=True)
