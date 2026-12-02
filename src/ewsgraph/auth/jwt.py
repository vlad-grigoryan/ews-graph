"""Read the claims of an access token without verifying it (for `ewsgraph doctor` and diagnostics).

Never use these claims to make a security decision: the signature is not checked. Graph checks it.
"""

from __future__ import annotations

import base64
import binascii
import json
from typing import Any


def decode_payload(token: str) -> dict[str, Any]:
    """Return the JSON payload of a JWS compact token (header.payload.signature), unverified.

    Raises ValueError for anything that is not such a token. The message never contains the token.
    """
    if not isinstance(token, str):
        raise TypeError(f"token must be a str, not {type(token).__name__}")
    parts = token.strip().split(".")
    if len(parts) != 3 or not parts[1]:
        raise ValueError("not a JWT: expected three dot-separated parts (header.payload.signature)")
    segment = parts[1]
    segment += "=" * (-len(segment) % 4)
    try:
        raw = base64.urlsafe_b64decode(segment.encode("ascii"))
        payload = json.loads(raw)
    except (binascii.Error, UnicodeError, ValueError) as exc:
        raise ValueError("not a JWT: the payload is not base64url-encoded JSON") from exc
    if not isinstance(payload, dict):
        raise ValueError("not a JWT: the payload is not a JSON object")
    return payload


def token_claims(token: str) -> dict[str, Any]:
    """The claims `ewsgraph doctor` needs, from an unverified access token.

    Returns {"roles": [...], "tid": str | None, "aud": str | None, "exp": int | None}.
    `roles` lists the application permissions in the token ([] when admin consent is missing);
    `tid` is the tenant, `aud` the audience (Graph is "https://graph.microsoft.com" or
    "00000003-0000-0000-c000-000000000000"), `exp` the expiry as a Unix timestamp.
    """
    payload = decode_payload(token)
    roles = payload.get("roles")
    if isinstance(roles, str):
        roles = [roles]
    elif not isinstance(roles, list):
        roles = []
    exp = payload.get("exp")
    try:
        exp = int(exp) if exp is not None and not isinstance(exp, bool) else None
    except (TypeError, ValueError):
        exp = None
    tid = payload.get("tid")
    aud = payload.get("aud")
    return {
        "roles": [str(r) for r in roles],
        "tid": tid if isinstance(tid, str) else None,
        "aud": aud if isinstance(aud, str) else None,
        "exp": exp,
    }
