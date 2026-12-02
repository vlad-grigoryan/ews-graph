"""Certificate credentials fail at construction, not at the first token request."""

from __future__ import annotations

import pytest
from auth_fakes import CLIENT_ID, GUID_TENANT

from ewsgraph.auth import OAuth2Credentials
from ewsgraph.auth.certificate import msal_client_credential, normalize_thumbprint


def cert_creds(**cert) -> OAuth2Credentials:
    return OAuth2Credentials(CLIENT_ID, tenant_id=GUID_TENANT, certificate=cert)


def test_key_and_thumbprint(cert_material):
    c = cert_creds(private_key=cert_material["private_key"], thumbprint=cert_material["thumbprint"])
    assert c.can_acquire and c.client_secret is None
    assert c.certificate == {"private_key": cert_material["private_key"],
                             "thumbprint": cert_material["thumbprint"]}
    assert cert_material["private_key"] not in repr(c)


def test_thumbprint_computed_from_certificate(cert_material):
    result = msal_client_credential({"private_key": cert_material["private_key"],
                                     "public_certificate": cert_material["public_certificate"]})
    assert result["thumbprint"] == cert_material["thumbprint"]
    assert result["public_certificate"] == cert_material["public_certificate"]


def test_bytes_pem_accepted(cert_material):
    result = msal_client_credential({"private_key": cert_material["private_key"].encode(),
                                     "thumbprint": cert_material["thumbprint"]})
    assert result["private_key"] == cert_material["private_key"]


def test_encrypted_key_needs_passphrase(cert_material):
    key = cert_material["encrypted_key"]
    with pytest.raises(ValueError, match="is encrypted: pass certificate\\['passphrase'\\]"):
        cert_creds(private_key=key, thumbprint=cert_material["thumbprint"])
    with pytest.raises(ValueError, match="wrong passphrase"):
        cert_creds(private_key=key, thumbprint=cert_material["thumbprint"], passphrase="nope")
    c = cert_creds(private_key=key, thumbprint=cert_material["thumbprint"], passphrase="s3cret")
    assert c.certificate["passphrase"] == "s3cret"


def test_passphrase_for_plain_key(cert_material):
    with pytest.raises(ValueError, match="not encrypted"):
        cert_creds(private_key=cert_material["private_key"], thumbprint=cert_material["thumbprint"],
                   passphrase="x")


@pytest.mark.parametrize(
    "cert, message",
    [
        ({"thumbprint": "A" * 40}, "needs 'private_key'"),
        ({"private_key": "not a pem", "thumbprint": "A" * 40}, "is not PEM"),
        ({"private_key": "-----BEGIN PRIVATE KEY-----\nAAAA\n-----END PRIVATE KEY-----\n",
          "thumbprint": "A" * 40}, "could not be loaded"),
        ({"private_key": "KEY", "thumbprint": "A" * 40, "pfx": "x"}, "unknown keys \\['pfx'\\]"),
    ],
)
def test_bad_certificate_dicts(cert, message):
    with pytest.raises(ValueError, match=message):
        msal_client_credential(cert)


def test_missing_thumbprint_and_certificate(cert_material):
    with pytest.raises(ValueError, match="needs 'thumbprint'"):
        cert_creds(private_key=cert_material["private_key"])


@pytest.mark.parametrize("thumbprint", ["A" * 64, "XYZ", "A" * 39])
def test_thumbprint_must_be_sha1_hex(cert_material, thumbprint):
    with pytest.raises(ValueError, match="40 hex digits"):
        cert_creds(private_key=cert_material["private_key"], thumbprint=thumbprint)


def test_thumbprint_normalisation():
    assert normalize_thumbprint("ab:cd " + "0" * 36) == "ABCD" + "0" * 36


def test_thumbprint_must_match_certificate(cert_material):
    with pytest.raises(ValueError, match="does not match"):
        cert_creds(private_key=cert_material["private_key"], thumbprint="0" * 40,
                   public_certificate=cert_material["public_certificate"])


def test_key_must_belong_to_certificate(cert_material):
    with pytest.raises(ValueError, match="does not belong"):
        cert_creds(private_key=cert_material["other_key"],
                   public_certificate=cert_material["public_certificate"])


def test_rsa_only(cert_material):
    with pytest.raises(ValueError, match="RSA"):
        cert_creds(private_key=cert_material["ec_key"], thumbprint=cert_material["thumbprint"])


def test_certificate_must_be_a_mapping():
    with pytest.raises(TypeError):
        OAuth2Credentials(CLIENT_ID, tenant_id=GUID_TENANT, certificate="/path/to/cert.pem")


def test_certificate_requires_tenant(cert_material):
    with pytest.raises(ValueError, match="tenant_id is required"):
        OAuth2Credentials(CLIENT_ID, certificate={"private_key": cert_material["private_key"],
                                                  "thumbprint": cert_material["thumbprint"]})
