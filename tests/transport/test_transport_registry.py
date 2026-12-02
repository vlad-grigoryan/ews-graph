"""Limiters shared per app + mailbox by every transport of the process (P8)."""

from __future__ import annotations

import gc
import threading
import uuid
import weakref
from dataclasses import dataclass

import httpx
import pytest

from ewsgraph import Configuration
from ewsgraph.contracts import MAX_CONCURRENT_PER_MAILBOX, GraphRequest
from ewsgraph.transport import SHARED_LIMITERS, HttpTransport, LimiterRegistry, MailboxLimits

MB = "shared@example.com"
OTHER = "other@example.com"
WAIT = 5.0  # generous timeout for thread synchronisation; only reached when a test fails


class Creds:
    def __init__(self, tenant_id=None, client_id=None):
        self.tenant_id = tenant_id
        self.client_id = client_id

    def get_token(self, force_refresh: bool = False) -> str:
        return "t"


@dataclass
class DataCreds:  # eq=True without frozen: __hash__ is None, so not hashable
    tenant_id: str | None = None
    client_id: str | None = None

    def get_token(self, force_refresh: bool = False) -> str:
        return "t"


class SlotCreds:  # hashable, but no __weakref__ slot: not weak-referenceable
    __slots__ = ("client_id", "tenant_id")

    def __init__(self):
        self.tenant_id = self.client_id = None

    def get_token(self, force_refresh: bool = False) -> str:
        return "t"


def app_ids() -> tuple[str, str]:
    """Fresh tenant/client ids: the process-wide registry outlives a single test."""
    return f"tenant-{uuid.uuid4()}.example", str(uuid.uuid4())


def get(mailbox: str = MB, **kw) -> GraphRequest:
    return GraphRequest("GET", f"/users/{mailbox}/messages", mailbox=mailbox, **kw)


@pytest.fixture
def transport():
    """transport(provider, handler=None, **HttpTransport kwargs) on the real clock and registry."""
    made: list[HttpTransport] = []

    def factory(provider, handler=None, **kw) -> HttpTransport:
        handler = handler or (lambda request: httpx.Response(200, json={}))
        t = HttpTransport(provider, http_client=httpx.Client(transport=httpx.MockTransport(handler)), **kw)
        made.append(t)
        return t

    yield factory
    for t in made:
        t.http_client.close()


# --- same app, same mailbox: one budget --------------------------------------------------------


def test_same_app_and_mailbox_share_semaphore_and_window(transport):
    tenant, client = app_ids()
    t1 = transport(Creds(tenant, client))
    t2 = transport(Creds(tenant.upper(), f" {client.upper()} "))  # another object, same app
    assert t1.limiter_registry is SHARED_LIMITERS is t2.limiter_registry
    lim = t1.limiter(MB)
    assert t2.limiter(MB.upper()) is lim and t2.limiter(MB).semaphore is lim.semaphore
    t1.send(get())
    t2.send(get())
    assert lim.requests_in_window() == 2  # one request window for both


def test_configurations_and_accounts_share_limiters():
    tenant, client = app_ids()
    c1 = Configuration(credentials=Creds(tenant, client))
    c2 = Configuration(credentials=Creds(tenant, client), max_connections=2)
    try:
        assert c1.transport is not c2.transport
        assert c1.transport.limiter(MB) is c2.transport.limiter(MB)
    finally:
        c1.transport.close()
        c2.transport.close()


class Gate:
    """Holds requests until released; counts concurrent ones, overall and per X-From header."""

    def __init__(self):
        self.cond = threading.Condition()
        self.active: dict[str, int] = {}
        self.max_total = 0
        self.max_by: dict[str, int] = {}
        self.released = threading.Event()

    def total(self) -> int:
        return sum(self.active.values())

    def __call__(self, request: httpx.Request) -> httpx.Response:
        who = request.headers.get("x-from", "?")
        with self.cond:
            self.active[who] = self.active.get(who, 0) + 1
            self.max_total = max(self.max_total, self.total())
            self.max_by[who] = max(self.max_by.get(who, 0), self.active[who])
            self.cond.notify_all()
        self.released.wait(WAIT)
        with self.cond:
            self.active[who] -= 1
            self.cond.notify_all()
        return httpx.Response(200, json={})

    def wait_for(self, predicate, timeout: float = WAIT) -> bool:
        with self.cond:
            return self.cond.wait_for(predicate, timeout)


def run_threads(jobs) -> tuple[list[threading.Thread], list]:
    results: list = []

    def run(t, req):
        try:
            results.append(t.send(req).status)
        except Exception as exc:  # pragma: no cover - surfaced by the assertions
            results.append(exc)

    threads = [threading.Thread(target=run, args=job, daemon=True) for job in jobs]
    for th in threads:
        th.start()
    return threads, results


def test_two_transports_together_stay_at_four_concurrent(transport):
    tenant, client = app_ids()
    gate = Gate()
    t1, t2 = transport(Creds(tenant, client), gate), transport(Creds(tenant, client), gate)
    threads, results = run_threads([(t1, get())] * 3 + [(t2, get())] * 3)
    assert gate.wait_for(lambda: gate.total() == 4)
    assert not gate.wait_for(lambda: gate.total() > 4, timeout=0.2)
    gate.released.set()
    for th in threads:
        th.join(WAIT)
    assert results == [200] * 6 and gate.max_total == 4


def test_lower_max_connections_is_a_local_cap_on_top_of_the_shared_four(transport):
    tenant, client = app_ids()
    gate = Gate()
    narrow = transport(Creds(tenant, client), gate, max_connections=1)
    wide = transport(Creds(tenant, client), gate)
    assert narrow.limiter(MB).max_connections == MAX_CONCURRENT_PER_MAILBOX  # the shared one is Graph's
    assert narrow.limiter(MB).limits == MailboxLimits()
    jobs = [(narrow, get(headers={"X-From": "narrow"}))] * 3 + [(wide, get(headers={"X-From": "wide"}))] * 4
    threads, results = run_threads(jobs)
    assert gate.wait_for(lambda: gate.total() == 4)
    assert not gate.wait_for(lambda: gate.total() > 4 or gate.active.get("narrow", 0) > 1, timeout=0.2)
    gate.released.set()
    for th in threads:
        th.join(WAIT)
    assert results == [200] * 7
    assert gate.max_total == 4 and gate.max_by["narrow"] == 1


# --- what is not shared ------------------------------------------------------------------------


def test_other_mailbox_or_other_app_is_independent(transport):
    tenant, client = app_ids()
    t1 = transport(Creds(tenant, client))
    assert t1.limiter(MB) is not t1.limiter(OTHER)
    other_app = transport(Creds(tenant, str(uuid.uuid4())))
    other_tenant = transport(Creds(f"x-{tenant}", client))
    assert other_app.limiter(MB) is not t1.limiter(MB)
    assert other_tenant.limiter(MB) is not t1.limiter(MB)
    t1.limiter(MB).back_off(30)
    assert t1.limiter(OTHER).blocked_for() == 0 and other_app.limiter(MB).blocked_for() == 0


def test_custom_limits_or_clock_get_a_private_registry(transport):
    tenant, client = app_ids()
    shared = transport(Creds(tenant, client))
    with_limits = transport(Creds(tenant, client), limits=MailboxLimits(max_requests=5))
    with_clock = transport(Creds(tenant, client), clock=lambda: 0.0)
    assert with_limits.limiter_registry is not SHARED_LIMITERS
    assert with_clock.limiter_registry is not SHARED_LIMITERS
    limiters = {id(t.limiter(MB)) for t in (shared, with_limits, with_clock)}
    assert len(limiters) == 3
    assert with_limits.limiter(MB).limits.max_requests == 5


# --- providers without ids ---------------------------------------------------------------------


@pytest.mark.parametrize("ids", [(None, None), ("tenant", None), ("", "client"), ("  ", "client"),
                                 (uuid.UUID(int=1), uuid.UUID(int=2))])
def test_provider_without_string_ids_is_keyed_by_the_object(transport, ids):
    provider = Creds(*ids)
    t1, t2 = transport(provider), transport(provider)
    assert t1.limiter(MB) is t2.limiter(MB)
    assert transport(Creds(*ids)).limiter(MB) is not t1.limiter(MB)  # another object, another budget
    assert t1.limiter(OTHER) is not t1.limiter(MB)


def test_weakly_keyed_entry_does_not_keep_the_provider_alive():
    registry = LimiterRegistry()
    provider = Creds()
    first = registry.get(provider, MB)
    assert registry.get(provider, MB.upper()) is first
    ref = weakref.ref(provider)
    del provider
    gc.collect()
    assert ref() is None
    assert len(registry._by_provider) == 0  # the entry went with the provider


def test_unhashable_provider_is_keyed_by_identity_and_kept_alive(transport):
    provider = DataCreds()
    with pytest.raises(TypeError):
        hash(provider)
    t1, t2 = transport(provider), transport(provider)
    assert t1.limiter(MB) is t2.limiter(MB)
    assert transport(DataCreds()).limiter(MB) is not t1.limiter(MB)  # equal, but another object

    registry = LimiterRegistry()
    other = DataCreds()
    first = registry.get(other, MB)
    ref = weakref.ref(other)
    del other
    gc.collect()
    assert ref() is not None  # held by the entry, so its id() cannot be reused by a new object
    assert registry.get(ref(), MB) is first


def test_provider_that_cannot_be_weakly_referenced(transport):
    provider = SlotCreds()
    with pytest.raises(TypeError):
        weakref.ref(provider)
    t1, t2 = transport(provider), transport(provider)
    assert t1.limiter(MB) is t2.limiter(MB)
    assert transport(SlotCreds()).limiter(MB) is not t1.limiter(MB)


def test_registry_rejects_an_empty_mailbox():
    with pytest.raises(ValueError):
        LimiterRegistry().get(Creds(), "  ")
