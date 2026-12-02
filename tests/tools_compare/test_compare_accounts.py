"""Building the two accounts (tools/compare_ews/compare.py). Offline: no token, no request.

The exchangelib tests need exchangelib (in .venv through the `live` extra, not in .venv310); there they
also make every HTTP send fail, to prove that building the Account contacts nobody.
"""

import sys

import pytest
from tools.compare_ews import compare
from tools.compare_ews.compare import (
    EWS_SCOPE,
    SetupError,
    build_ewsgraph_account,
    build_exchangelib_account,
    ews_token_from_certificate,
)

from ewsgraph.testing.live import LiveConfig

TENANT = "00000000-0000-0000-0000-000000000001"
CLIENT = "00000000-0000-0000-0000-000000000002"
SECRET_CONFIG = LiveConfig(TENANT, CLIENT, "user@example.com", client_secret="s3cr3t", ews_enabled=True)
CERT_CONFIG = LiveConfig(
    TENANT,
    CLIENT,
    "user@example.com",
    certificate_path="/nonexistent/key.pem",
    certificate_thumbprint="AB" * 20,
    ews_enabled=True,
)


@pytest.fixture
def exchangelib(monkeypatch):
    module = pytest.importorskip("exchangelib")
    import requests.adapters

    def no_network(*args, **kwargs):
        raise AssertionError("building the exchangelib Account sent an HTTP request")

    monkeypatch.setattr(requests.adapters.HTTPAdapter, "send", no_network)
    return module


def test_exchangelib_account_for_app_only_ews(exchangelib):
    from exchangelib.version import EXCHANGE_O365

    account = build_exchangelib_account(SECRET_CONFIG, "shared@example.com")
    assert account.access_type == exchangelib.IMPERSONATION
    assert account.primary_smtp_address == "shared@example.com"
    assert account.default_timezone == exchangelib.UTC
    config = account.protocol.config
    assert config.service_endpoint == "https://outlook.office365.com/EWS/Exchange.asmx"
    assert config.version.build == EXCHANGE_O365
    credentials = config.credentials
    assert isinstance(credentials, exchangelib.OAuth2Credentials)
    assert (credentials.client_id, credentials.client_secret, credentials.tenant_id) == (
        CLIENT,
        "s3cr3t",
        TENANT,
    )
    assert credentials.identity.primary_smtp_address == "shared@example.com"
    assert credentials.scope == [EWS_SCOPE]


def test_exchangelib_account_with_a_certificate_uses_a_prefetched_token(exchangelib, monkeypatch):
    token = {"access_token": "eyJ.token", "token_type": "Bearer", "expires_in": 3600, "expires_at": 1e10}
    monkeypatch.setattr(compare, "ews_token_from_certificate", lambda config: token)
    account = build_exchangelib_account(CERT_CONFIG, "user@example.com")
    credentials = account.protocol.config.credentials
    assert credentials.client_secret is None and credentials.access_token == token


def test_missing_exchangelib_is_a_setup_error(monkeypatch):
    monkeypatch.setitem(sys.modules, "exchangelib", None)
    with pytest.raises(SetupError, match=r"pip install -e '\.\[live\]'"):
        build_exchangelib_account(SECRET_CONFIG, "user@example.com")


class FakeApp:
    instances = []

    def __init__(self, client_id, client_credential=None, authority=None):
        self.args = (client_id, client_credential, authority)
        self.scopes = None
        FakeApp.instances.append(self)

    def acquire_token_for_client(self, scopes):
        self.scopes = scopes
        return FakeApp.result


@pytest.fixture
def fake_msal(monkeypatch):
    import msal

    import ewsgraph.testing.live as live

    class Credentials:
        certificate = {"private_key": "PEM", "thumbprint": "AB" * 20}

    FakeApp.instances = []
    monkeypatch.setattr(msal, "ConfidentialClientApplication", FakeApp)
    monkeypatch.setattr(live, "live_credentials", lambda config: Credentials())
    return FakeApp


def test_certificate_token_for_ews(fake_msal):
    fake_msal.result = {
        "access_token": "eyJ.tok",
        "token_type": "Bearer",
        "expires_in": 3599,
        "token_source": "x",
    }
    token = ews_token_from_certificate(CERT_CONFIG, now=lambda: 1000.0)
    assert token == {
        "access_token": "eyJ.tok",
        "token_type": "Bearer",
        "expires_in": 3599,
        "expires_at": 4599.0,
    }
    (app,) = fake_msal.instances
    assert app.args == (
        CLIENT,
        {"private_key": "PEM", "thumbprint": "AB" * 20},
        f"https://login.microsoftonline.com/{TENANT}",
    )
    assert app.scopes == ["https://outlook.office365.com/.default"]


def test_refused_certificate_token_is_a_setup_error(fake_msal):
    fake_msal.result = {"error": "invalid_client", "error_description": "AADSTS700027: bad\n assertion"}
    with pytest.raises(SetupError, match="invalid_client: AADSTS700027: bad assertion"):
        ews_token_from_certificate(CERT_CONFIG)


def test_ewsgraph_account_is_built_from_the_live_config():
    account = build_ewsgraph_account(SECRET_CONFIG, "shared@example.com")
    assert account.primary_smtp_address == "shared@example.com"
    assert account.config.credentials.client_id == CLIENT
