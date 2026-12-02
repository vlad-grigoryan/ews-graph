"""Fixtures for the auth tests (no network: msal.ConfidentialClientApplication is replaced)."""

from __future__ import annotations

import datetime as dt
from typing import Any

import msal
import pytest
from auth_fakes import FakeMsal


@pytest.fixture
def fake_msal(monkeypatch) -> FakeMsal:
    fake = FakeMsal()
    monkeypatch.setattr(msal, "ConfidentialClientApplication", fake)
    return fake


@pytest.fixture(scope="session")
def cert_material() -> dict[str, Any]:
    """An RSA key, a matching self-signed certificate, its SHA-1 thumbprint, and a foreign key."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import ec, rsa
    from cryptography.x509.oid import NameOID

    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    other = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "ewsgraph-test")])
    now = dt.datetime.now(dt.timezone.utc)
    cert = (
        x509.CertificateBuilder()
        .subject_name(name).issuer_name(name).public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - dt.timedelta(days=1)).not_valid_after(now + dt.timedelta(days=30))
        .sign(key, hashes.SHA256())
    )

    def pem(k, password: bytes | None = None) -> str:
        enc = (serialization.BestAvailableEncryption(password) if password
               else serialization.NoEncryption())
        return k.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8, enc).decode()

    return {
        "private_key": pem(key),
        "encrypted_key": pem(key, b"s3cret"),
        "other_key": pem(other),
        "ec_key": pem(ec.generate_private_key(ec.SECP256R1())),
        "public_certificate": cert.public_bytes(serialization.Encoding.PEM).decode(),
        "thumbprint": cert.fingerprint(hashes.SHA1()).hex().upper(),
    }
