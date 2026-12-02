"""The import line of the exchangelib docs' app-only OAuth example works unchanged. Offline.

Found 11.11.2026 by running that example against the test tenant: `from ewsgraph import OAUTH2,
Identity` failed with ImportError before any request was sent.
"""

import pytest

import ewsgraph
from ewsgraph import (  # the exchangelib docs' import line, only the package name changed
    IMPERSONATION,
    OAUTH2,
    Account,
    Configuration,
    Identity,
    OAuth2Credentials,
)

# exchangelib 5.6 values (exchangelib.transport); exchangelib is optional, so they are written out here
AUTH_TYPES = {
    "NOAUTH": "no authentication",
    "NTLM": "NTLM",
    "BASIC": "basic",
    "DIGEST": "digest",
    "GSSAPI": "gssapi",
    "SSPI": "sspi",
    "OAUTH2": "OAuth 2.0",
    "CBA": "CBA",
}


@pytest.mark.parametrize("name, value", sorted(AUTH_TYPES.items()))
def test_auth_types_have_exchangelib_values(name, value):
    assert getattr(ewsgraph, name) == value
    assert name in ewsgraph.__all__


def test_the_docs_example_builds_an_account_without_a_request():
    mailbox = "john@example.com"
    credentials = OAuth2Credentials(
        client_id="id", client_secret="secret", tenant_id="contoso.onmicrosoft.com",
        identity=Identity(primary_smtp_address=mailbox),
    )
    config = Configuration(server="outlook.office365.com", credentials=credentials, auth_type=OAUTH2)
    account = Account(primary_smtp_address=mailbox, config=config, autodiscover=False,
                      access_type=IMPERSONATION)
    assert account.primary_smtp_address == mailbox
    assert credentials.identity.primary_smtp_address == mailbox


def test_identity_takes_exchangelib_keywords_only():
    identity = Identity(smtp_address="a@example.com", upn="a@example.com", sid="S-1-5-21")
    assert (identity.primary_smtp_address, identity.smtp_address) == (None, "a@example.com")
    with pytest.raises(TypeError):
        Identity("a@example.com")  # exchangelib's EWSElement takes keywords only, too
    assert "Identity" in ewsgraph.__all__ and "Identity" in ewsgraph.auth.__all__
