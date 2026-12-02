"""Fixtures for HTTP-level transport tests: httpx.MockTransport, a fake clock, no real sleeping."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import httpx
import pytest

from ewsgraph.transport import HttpTransport


class FakeClock:
    """Monotonic clock whose sleep() only advances time and records the wait."""

    def __init__(self, start: float = 1_000.0):
        self.now = start
        self.sleeps: list[float] = []

    def __call__(self) -> float:
        return self.now

    def sleep(self, seconds: float) -> None:
        self.sleeps.append(seconds)
        self.now += seconds


class Tokens:
    """TokenProvider stub: 't1' from the cache, 't2', 't3', ... after each forced refresh."""

    client_id = "client"
    tenant_id = "tenant"

    def __init__(self) -> None:
        self.calls: list[bool] = []
        self.generation = 1

    def get_token(self, force_refresh: bool = False) -> str:
        self.calls.append(force_refresh)
        if force_refresh:
            self.generation += 1
        return f"t{self.generation}"


class Graph:
    """Scripted Graph: answers queued httpx.Responses (or callables) in order, records requests."""

    def __init__(self, *script: httpx.Response | Callable[[httpx.Request], httpx.Response]):
        self.script = list(script)
        self.requests: list[httpx.Request] = []

    def __call__(self, request: httpx.Request) -> httpx.Response:
        self.requests.append(request)
        if not self.script:
            raise AssertionError(f"unexpected request {request.method} {request.url}")
        item = self.script.pop(0)
        return item(request) if callable(item) else item


@pytest.fixture
def clock() -> FakeClock:
    return FakeClock()


@pytest.fixture
def tokens() -> Tokens:
    return Tokens()


@pytest.fixture
def make_transport(clock: FakeClock, tokens: Tokens):
    """make_transport(*script, token_provider=tokens, **HttpTransport kwargs) -> (transport, graph).

    The fake clock gives every transport a private limiter registry (see HttpTransport), so tests
    do not share limiter state through the process-wide registry.
    """
    made: list[HttpTransport] = []

    def factory(*script: Any, token_provider: Any = None, **kw: Any) -> tuple[HttpTransport, Graph]:
        graph = Graph(*script)
        kw.setdefault("sleep", clock.sleep)
        kw.setdefault("clock", clock)
        kw.setdefault("rng", lambda: 0.0)
        kw.setdefault("http_client", httpx.Client(transport=httpx.MockTransport(graph)))
        transport = HttpTransport(tokens if token_provider is None else token_provider, **kw)
        made.append(transport)
        return transport, graph

    yield factory
    for transport in made:
        transport.http_client.close()
