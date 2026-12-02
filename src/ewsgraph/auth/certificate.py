"""Validate certificate credentials up front and shape them for MSAL's `client_credential`.

MSAL only parses the private key when it signs the first client assertion, so a wrong key, a wrong
passphrase or a thumbprint that does not belong to the certificate would otherwise surface as an
AADSTS700027 at the first request. Here they fail when OAuth2Credentials is constructed.
`cryptography` is a hard dependency of msal, so it is always importable.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from typing import Any

ALLOWED_KEYS = ("private_key", "thumbprint", "public_certificate", "passphrase")
_SHA1_HEX = re.compile(r"[0-9A-F]{40}")


def _pem_text(value: Any, name: str) -> str:
    if isinstance(value, bytes):
        try:
            value = value.decode("ascii")
        except UnicodeDecodeError as exc:
            raise ValueError(f"certificate[{name!r}] must be PEM text (ASCII)") from exc
    if not isinstance(value, str):
        raise TypeError(f"certificate[{name!r}] must be PEM text (str), not {type(value).__name__}")
    if "-----BEGIN" not in value:
        raise ValueError(f"certificate[{name!r}] is not PEM: it must contain a '-----BEGIN ...' line")
    return value


def normalize_thumbprint(thumbprint: Any) -> str:
    """'ab:cd ef...' -> 'ABCDEF...'; must be the 40-hex-digit SHA-1 thumbprint Entra ID shows."""
    if not isinstance(thumbprint, str):
        raise TypeError(f"certificate['thumbprint'] must be a str, not {type(thumbprint).__name__}")
    value = re.sub(r"[\s:]", "", thumbprint).upper()
    if not _SHA1_HEX.fullmatch(value):
        raise ValueError(
            "certificate['thumbprint'] must be the SHA-1 thumbprint shown in Entra ID > "
            "Certificates & secrets (40 hex digits)"
        )
    return value


def msal_client_credential(certificate: Mapping[str, Any]) -> dict[str, Any]:
    """Check the certificate dict and return the dict MSAL takes as `client_credential`.

    Keys: private_key (PEM, required), thumbprint (SHA-1 hex), public_certificate (PEM; enables
    Subject Name/Issuer auth via the x5c header), passphrase (for an encrypted private_key).
    Either thumbprint or public_certificate is needed; with only the certificate, the SHA-1
    thumbprint is computed from it.
    """
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa

    if not isinstance(certificate, Mapping):
        raise TypeError(
            "certificate must be a dict with 'private_key' and 'thumbprint' "
            f"(optionally 'public_certificate', 'passphrase'), not {type(certificate).__name__}"
        )
    unknown = sorted(set(certificate) - set(ALLOWED_KEYS))
    if unknown:
        raise ValueError(f"certificate has unknown keys {unknown}; allowed: {list(ALLOWED_KEYS)}")
    if not certificate.get("private_key"):
        raise ValueError("certificate needs 'private_key' (the PEM private key of the app's certificate)")

    private_key = _pem_text(certificate["private_key"], "private_key")
    passphrase = certificate.get("passphrase") or None
    if passphrase is not None and not isinstance(passphrase, (str, bytes)):
        raise TypeError("certificate['passphrase'] must be a str or bytes")
    password = passphrase.encode("utf-8") if isinstance(passphrase, str) else passphrase
    try:
        key = serialization.load_pem_private_key(private_key.encode("ascii"), password=password)
    except TypeError as exc:  # encrypted without passphrase, or passphrase for a plain key
        if password is None:
            raise ValueError(
                "certificate['private_key'] is encrypted: pass certificate['passphrase']"
            ) from exc
        raise ValueError(
            "certificate['passphrase'] was given but certificate['private_key'] is not encrypted"
        ) from exc
    except ValueError as exc:
        raise ValueError(
            "certificate['private_key'] could not be loaded: not a PEM private key, or a wrong passphrase"
        ) from exc
    if not isinstance(key, rsa.RSAPrivateKey):
        raise ValueError(
            "certificate['private_key'] must be an RSA key: Entra ID signs client assertions with RSA"
        )

    result: dict[str, Any] = {"private_key": private_key}
    cert_thumbprint = None
    public_certificate = certificate.get("public_certificate")
    if public_certificate:
        pem = _pem_text(public_certificate, "public_certificate")
        try:
            cert = x509.load_pem_x509_certificate(pem.encode("ascii"))
        except ValueError as exc:
            raise ValueError("certificate['public_certificate'] is not a PEM X.509 certificate") from exc
        if cert.public_key().public_numbers() != key.public_key().public_numbers():
            raise ValueError(
                "certificate['private_key'] does not belong to certificate['public_certificate']"
            )
        cert_thumbprint = cert.fingerprint(hashes.SHA1()).hex().upper()  # Entra's x5t is SHA-1
        result["public_certificate"] = pem

    thumbprint = certificate.get("thumbprint")
    if thumbprint:
        thumbprint = normalize_thumbprint(thumbprint)
        if cert_thumbprint is not None and thumbprint != cert_thumbprint:
            raise ValueError(
                "certificate['thumbprint'] does not match certificate['public_certificate'] "
                f"(its SHA-1 thumbprint is {cert_thumbprint})"
            )
    elif cert_thumbprint is not None:
        thumbprint = cert_thumbprint
    else:
        raise ValueError(
            "certificate needs 'thumbprint' (SHA-1, shown in Entra ID > Certificates & secrets) "
            "or 'public_certificate' to compute it from"
        )
    result["thumbprint"] = thumbprint
    if passphrase is not None:
        result["passphrase"] = passphrase  # MSAL takes str or bytes
    return result
