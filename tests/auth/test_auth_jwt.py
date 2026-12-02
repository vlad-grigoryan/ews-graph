"""Unverified JWT claims for `ewsgraph doctor`."""

from __future__ import annotations

import base64

import pytest
from auth_fakes import GUID_TENANT, make_jwt

from ewsgraph.auth import decode_payload, token_claims


def test_claims_of_an_app_only_graph_token():
    token = make_jwt(roles=["Mail.ReadWrite", "Mail.Send"], tid=GUID_TENANT,
                     aud="https://graph.microsoft.com", exp=1767225600, appid="x")
    assert token_claims(token) == {
        "roles": ["Mail.ReadWrite", "Mail.Send"],
        "tid": GUID_TENANT,
        "aud": "https://graph.microsoft.com",
        "exp": 1767225600,
    }
    assert decode_payload(token)["appid"] == "x"


def test_missing_claims_have_defaults():
    assert token_claims(make_jwt(sub="x")) == {"roles": [], "tid": None, "aud": None, "exp": None}


def test_odd_claim_types():
    claims = token_claims(make_jwt(roles="Mail.Read", exp="1767225600", aud=["a", "b"]))
    assert claims["roles"] == ["Mail.Read"] and claims["exp"] == 1767225600 and claims["aud"] is None
    assert token_claims(make_jwt(exp="soon"))["exp"] is None


def test_unpadded_payload_lengths():
    for n in range(1, 6):  # payload lengths that need 0..3 padding characters
        token = make_jwt(tid="t" * n)
        assert token_claims(token)["tid"] == "t" * n


@pytest.mark.parametrize(
    "token",
    ["", "opaque-token", "a.b", "a..c", "a.!!!.c", "a." + base64.urlsafe_b64encode(b"[1]").decode() + ".c",
     "a." + base64.urlsafe_b64encode(b"\xff\xfe").decode() + ".c"],
)
def test_not_a_jwt(token):
    with pytest.raises(ValueError, match="not a JWT") as info:
        token_claims(token)
    if token:
        assert token not in str(info.value)


def test_type_error_for_non_str():
    with pytest.raises(TypeError):
        token_claims(b"a.b.c")
