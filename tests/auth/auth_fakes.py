"""Offline doubles for the auth tests: a fake msal.ConfidentialClientApplication and JWTs.

Named auth_fakes (not conftest/helpers) so it cannot collide with other test directories."""

from __future__ import annotations

import base64
import itertools
import json
import threading
import time
from typing import Any

GUID_TENANT = "72f988bf-86f1-41af-91ab-2d7cd011db47"
CLIENT_ID = "11111111-2222-3333-4444-555555555555"


def make_jwt(**claims: Any) -> str:
    def seg(obj: Any) -> str:
        return base64.urlsafe_b64encode(json.dumps(obj).encode()).rstrip(b"=").decode()

    return f"{seg({'alg': 'RS256', 'typ': 'JWT'})}.{seg(claims)}.c2lnbmF0dXJl"


class FakeMsal:
    """Stands in for msal.ConfidentialClientApplication with an MSAL-like cache.

    Cache rule copied from msal: an entry with less than 5 minutes left is a miss. `script` holds
    what the identity provider answers, in order: dicts (MSAL results) or exceptions to raise.
    When it is empty the IdP issues a new JWT with Mail roles.
    """

    def __init__(self) -> None:
        self.apps: list[FakeApp] = []
        self.script: list[Any] = []
        self.idp_calls = 0
        self.removals = 0
        self.idp_delay = 0.0
        self.expires_in = 3600
        self.construct_error: Exception | None = None
        self._counter = itertools.count(1)
        self._lock = threading.Lock()

    def __call__(self, client_id, client_credential=None, authority=None, **kwargs) -> FakeApp:
        if self.construct_error is not None:
            raise self.construct_error
        app = FakeApp(self, client_id, client_credential, authority, kwargs)
        self.apps.append(app)
        return app

    def next_token(self) -> str:
        n = next(self._counter)
        return make_jwt(n=n, roles=["Mail.ReadWrite", "Mail.Send"], tid=GUID_TENANT,
                        aud="https://graph.microsoft.com", exp=int(time.time()) + self.expires_in)


class FakeApp:
    def __init__(self, fake: FakeMsal, client_id, client_credential, authority, kwargs) -> None:
        self.fake = fake
        self.client_id = client_id
        self.client_credential = client_credential
        self.authority = authority
        self.kwargs = kwargs
        self.cache: dict[tuple[str, ...], tuple[str, float]] = {}

    def acquire_token_for_client(self, scopes, claims_challenge=None, **kwargs) -> dict:
        if kwargs.get("force_refresh"):
            raise ValueError("Historically, this method does not support force_refresh behavior. ")
        key = tuple(scopes)
        entry = self.cache.get(key)
        now = time.time()
        if entry and entry[1] - now >= 300:
            return {"access_token": entry[0], "token_type": "Bearer",
                    "expires_in": int(entry[1] - now), "token_source": "cache"}
        with self.fake._lock:
            self.fake.idp_calls += 1
            scripted = self.fake.script.pop(0) if self.fake.script else None
        if self.fake.idp_delay:
            time.sleep(self.fake.idp_delay)
        if isinstance(scripted, BaseException):
            raise scripted
        if scripted is None:
            scripted = {"access_token": self.fake.next_token(), "token_type": "Bearer",
                        "expires_in": self.fake.expires_in}
        result = dict(scripted)
        if "access_token" in result:
            self.cache[key] = (result["access_token"], now + float(result.get("expires_in", 3600)))
            result["token_source"] = "identity_provider"
        return result

    def remove_tokens_for_client(self) -> None:
        self.fake.removals += 1
        self.cache.clear()
