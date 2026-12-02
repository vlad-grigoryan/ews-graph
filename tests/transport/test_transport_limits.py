"""Per-mailbox limits: semaphore (threads), request window with smooth slowdown, upload byte window,
accounting at dispatch."""

from __future__ import annotations

import bisect
import sys
import threading
import time

import httpx
import pytest

from ewsgraph import errors
from ewsgraph.contracts import GraphRequest
from ewsgraph.transport import MailboxLimiter, MailboxLimits
from ewsgraph.transport.limits import BACK_OFF, REQUEST_WINDOW, UPLOAD_WINDOW

A = "a@example.com"
B = "b@example.com"
WAIT = 5.0  # generous timeout for thread synchronisation; only reached when a test fails


def ok() -> httpx.Response:
    return httpx.Response(200, json={})


def get(mailbox: str | None = A) -> GraphRequest:
    return GraphRequest("GET", f"/users/{mailbox}/messages", mailbox=mailbox)


# --- concurrency (real threads, httpx.MockTransport) -------------------------------------------


class Gate:
    """MockTransport handler that holds requests of one mailbox until released and tracks concurrency."""

    def __init__(self, held_mailbox: str):
        self.held = held_mailbox
        self.cond = threading.Condition()
        self.active = 0
        self.max_active = 0
        self.released = threading.Event()

    def __call__(self, request: httpx.Request) -> httpx.Response:
        if self.held not in str(request.url):
            return ok()
        with self.cond:
            self.active += 1
            self.max_active = max(self.max_active, self.active)
            self.cond.notify_all()
        self.released.wait(WAIT)
        with self.cond:
            self.active -= 1
            self.cond.notify_all()
        return ok()

    def wait_for(self, predicate, timeout: float = WAIT) -> bool:
        with self.cond:
            return self.cond.wait_for(predicate, timeout)


def start(transport, requests: list[GraphRequest]) -> tuple[list[threading.Thread], list]:
    results: list = []

    def run(req):
        try:
            results.append(transport.send(req).status)
        except Exception as exc:  # pragma: no cover - surfaced by the assertions below
            results.append(exc)

    threads = [threading.Thread(target=run, args=(r,), daemon=True) for r in requests]
    for th in threads:
        th.start()
    return threads, results


def gated_transport(make_transport, gate: Gate, **kw):
    return make_transport(http_client=httpx.Client(transport=httpx.MockTransport(gate)), **kw)[0]


def test_semaphore_never_exceeds_four_per_mailbox(make_transport):
    gate = Gate(A)
    t = gated_transport(make_transport, gate)
    threads, results = start(t, [get(A) for _ in range(10)])
    assert gate.wait_for(lambda: gate.active == 4)
    # Give the six other threads every chance to slip past the semaphore before releasing.
    assert not gate.wait_for(lambda: gate.active > 4, timeout=0.2)
    gate.released.set()
    for th in threads:
        th.join(WAIT)
    assert results == [200] * 10
    assert gate.max_active == 4


def test_max_connections_lower_than_four(make_transport):
    gate = Gate(A)
    t = gated_transport(make_transport, gate, max_connections=2)
    threads, results = start(t, [get(A) for _ in range(5)])
    assert gate.wait_for(lambda: gate.active == 2)
    assert not gate.wait_for(lambda: gate.active > 2, timeout=0.1)
    gate.released.set()
    for th in threads:
        th.join(WAIT)
    assert results == [200] * 5 and gate.max_active == 2


def test_other_mailboxes_are_not_blocked(make_transport):
    gate = Gate(A)
    t = gated_transport(make_transport, gate)
    held, _ = start(t, [get(A) for _ in range(6)])
    assert gate.wait_for(lambda: gate.active == 4)  # mailbox A is saturated
    others, results = start(t, [get(B), get(B), get(None)])
    for th in others:
        th.join(WAIT)
    assert results == [200, 200, 200]  # B and tenant-level calls completed while A is still held
    assert gate.active == 4
    gate.released.set()
    for th in held:
        th.join(WAIT)


def test_limiters_are_per_mailbox_case_insensitive(make_transport):
    t, _ = make_transport()
    assert t.limiter("A@Example.com") is t.limiter(A)
    assert t.limiter(A) is not t.limiter(B)
    assert t.limiter(None) is None


# --- request window ----------------------------------------------------------------------------


def limiter(clock, **kw) -> MailboxLimiter:
    return MailboxLimiter(MailboxLimits(**kw), clock=clock)


def start_when_allowed(lim: MailboxLimiter, clock, body_bytes: int = 0) -> float:
    """Ask, sleep, ask again until the start is recorded; return the recorded start time."""
    while True:
        wait, reason = lim.try_start(body_bytes)
        if wait <= 0:
            assert reason is None
            return clock.now
        clock.sleep(wait)


def test_no_delay_below_the_slowdown_threshold(clock):
    lim = limiter(clock, max_requests=100, request_window=60, slowdown_from=0.8)
    assert [lim.try_start() for _ in range(81)] == [(0.0, None)] * 81
    assert lim.requests_in_window() == 81


def test_smooth_slowdown_then_steady_rate(clock):
    lim = limiter(clock, max_requests=100, request_window=60, slowdown_from=0.8)
    t0 = clock.now
    for _ in range(80):
        assert lim.try_start() == (0.0, None)
    starts = [start_when_allowed(lim, clock) for _ in range(20)]  # requests 81..100, sent back to back
    gaps = [b - a for a, b in zip([t0, *starts], starts, strict=False)]
    assert gaps == sorted(gaps) and gaps[0] == 0.0  # spacing grows step by step, no cliff
    # At 90 requests in the window the spacing equals the sustainable rate: window / max_requests.
    assert gaps[10] == pytest.approx(60 / 100)
    assert starts[-1] - t0 < 60  # well before the hard stop


def test_hard_stop_waits_for_the_oldest_request_to_leave_the_window(clock):
    lim = limiter(clock, max_requests=5, request_window=60, slowdown_from=1.0)
    for _ in range(5):
        assert lim.try_start() == (0.0, None)
        clock.now += 1  # requests at t=1000..1004
    assert clock.now == 1005
    assert lim.try_start() == (pytest.approx(55.0), REQUEST_WINDOW)  # t=1000 expires at t=1060
    # Nothing was booked: asking again gives the same answer and the window still holds 5 starts.
    assert lim.try_start() == (pytest.approx(55.0), REQUEST_WINDOW)
    assert lim.requests_in_window() == 5
    clock.now = 1060
    assert lim.try_start() == (0.0, None)
    assert lim.starts_in_window() == (1001.0, 1002.0, 1003.0, 1004.0, 1060.0)


def test_window_never_holds_more_than_the_limit(clock):
    lim = limiter(clock, max_requests=50, request_window=10, slowdown_from=0.8)
    starts = [start_when_allowed(lim, clock) for _ in range(400)]  # a client as fast as allowed
    for i, s in enumerate(starts):
        in_window = sum(1 for x in starts[: i + 1] if x > s - 10)
        assert in_window <= 50
    assert lim.requests_in_window() <= 50


class SharedClock:
    """Thread-safe fake clock: sleep() advances shared time (sleeps of parallel threads add up)."""

    def __init__(self, start: float = 1_000.0):
        self.now = start
        self.lock = threading.Lock()

    def __call__(self) -> float:
        with self.lock:
            return self.now

    def sleep(self, seconds: float) -> None:
        with self.lock:
            self.now += seconds


class RecordingLimiter(MailboxLimiter):
    """Logs every recorded start (inside the limiter lock, so the log is exactly what was counted)."""

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.log: list[float] = []

    def _record(self, now: float, body_bytes: int) -> None:
        super()._record(now, body_bytes)
        self.log.append(now)


@pytest.fixture
def interleaved_threads():
    """Switch threads as often as CPython allows, so the race below really interleaves."""
    previous = sys.getswitchinterval()
    sys.setswitchinterval(1e-6)
    yield
    sys.setswitchinterval(previous)


@pytest.mark.parametrize("slowdown_from", [0.8, 1.0])
def test_threads_never_exceed_ten_thousand_per_ten_minutes(slowdown_from, interleaved_threads):
    # Graph's limit, raced by 8 threads for 12 000 starts. slowdown_from=1.0 sends straight into
    # the hard stop; 0.8 is the default smooth slowdown.
    clock = SharedClock()
    lim = RecordingLimiter(MailboxLimits(slowdown_from=slowdown_from), clock=clock)
    per_thread, threads_n = 1_500, 8
    barrier = threading.Barrier(threads_n)

    def run():
        barrier.wait(WAIT)
        done = 0
        while done < per_thread:
            wait, _ = lim.try_start()
            if wait > 0:
                clock.sleep(wait)
            else:
                done += 1

    threads = [threading.Thread(target=run, daemon=True) for _ in range(threads_n)]
    for th in threads:
        th.start()
    for th in threads:
        th.join(60)
    assert not any(th.is_alive() for th in threads)
    starts = lim.log
    assert len(starts) == per_thread * threads_n
    assert starts == sorted(starts)  # recorded under the lock, with the clock read under the lock
    worst = max(i + 1 - bisect.bisect_right(starts, s - 600.0) for i, s in enumerate(starts))
    assert worst <= 10_000
    if slowdown_from == 1.0:
        assert worst == 10_000  # the hard stop was really reached, and held


# --- accounting at dispatch (P9) ---------------------------------------------------------------


def recording_client(clock, dispatched: list[float], hold=None) -> httpx.Client:
    """MockTransport that notes the (fake) time each request reaches it; ``hold(n)`` may block."""

    def handler(request: httpx.Request) -> httpx.Response:
        dispatched.append(clock())
        if hold is not None:
            hold(len(dispatched))
        return ok()

    return httpx.Client(transport=httpx.MockTransport(handler))


def test_start_is_recorded_when_the_semaphore_is_finally_acquired(make_transport, clock):
    dispatched: list[float] = []
    first_in, release = threading.Event(), threading.Event()

    def hold(n):
        if n == 1:
            first_in.set()
            release.wait(WAIT)

    t = make_transport(http_client=recording_client(clock, dispatched, hold), max_connections=1)[0]
    first, r1 = start(t, [get(A)])
    assert first_in.wait(WAIT)
    second, r2 = start(t, [get(A)])
    time.sleep(0.2)  # let the second request reach the (full) semaphore
    clock.now += 100  # ...and wait there for 100 s of fake time
    release.set()
    for th in first + second:
        th.join(WAIT)
    assert r1 == [200] and r2 == [200]
    assert dispatched == [1000.0, 1100.0]
    assert t.limiter(A).starts_in_window() == (1000.0, 1100.0)  # counted when sent, not when asked


def test_slow_token_acquisition_is_not_counted_as_an_earlier_start(make_transport, clock):
    class SlowTokens:
        client_id = tenant_id = None

        def get_token(self, force_refresh: bool = False) -> str:
            clock.now += 30  # Entra takes 30 s to answer
            return "t"

    dispatched: list[float] = []
    t = make_transport(http_client=recording_client(clock, dispatched), token_provider=SlowTokens())[0]
    t.send(get(A))
    t.send(get(A))
    assert dispatched == [1030.0, 1060.0]
    assert t.limiter(A).starts_in_window() == (1030.0, 1060.0)


def test_late_wake_up_is_decided_again_at_the_real_time(make_transport, clock):
    lateness = [5.0]  # the first sleep returns 5 s later than asked, the others on time

    def late_sleep(seconds: float) -> None:
        clock.sleep(seconds)
        clock.now += lateness.pop() if lateness else 0.0

    dispatched: list[float] = []
    t = make_transport(http_client=recording_client(clock, dispatched), sleep=late_sleep,
                       limits=MailboxLimits(max_requests=2, request_window=100, slowdown_from=1.0))[0]
    for _ in range(5):
        t.send(get(A))
    # The 3rd request was due at 1100 but woke at 1105: it counts from 1105, so the 5th waits for
    # 1205. Booking the slot at 1100 would have let the 5th go at 1200, three requests in (1100, 1200].
    assert dispatched == [1000.0, 1000.0, 1105.0, 1105.0, 1205.0]
    for d in dispatched:
        assert sum(1 for x in dispatched if d - 100 < x <= d) <= 2


def test_transport_paces_through_the_request_window(make_transport, clock):
    t, graph = make_transport(*[ok() for _ in range(7)],
                              limits=MailboxLimits(max_requests=5, request_window=60, slowdown_from=1.0))
    for _ in range(6):
        t.send(get(A))
    assert clock.sleeps == [60.0]  # the 6th request waits for the window, without hitting Graph
    t.send(get(B))  # another mailbox has its own window
    assert clock.sleeps == [60.0] and len(graph.requests) == 7


def test_retries_count_against_the_window(make_transport):
    t, _ = make_transport(httpx.Response(429, headers={"Retry-After": "1"}), ok())
    t.send(get(A))
    assert t.limiter(A).requests_in_window() == 2


# --- upload byte window ------------------------------------------------------------------------


def test_upload_window_pauses_until_bytes_expire(clock):
    lim = limiter(clock, max_upload_bytes=100, upload_window=300)
    assert lim.try_start(60) == (0.0, None)
    clock.now += 100
    assert lim.try_start(60) == (200.0, UPLOAD_WINDOW)  # nothing recorded: try again after 200 s
    assert lim.uploaded_in_window() == 60 and lim.requests_in_window() == 1
    assert lim.try_start(0) == (0.0, None)  # reads are not held up by a full upload window
    clock.now += 200
    assert lim.try_start(60) == (0.0, None)
    assert lim.uploaded_in_window() == 60


def test_upload_wait_frees_only_what_is_needed(clock):
    lim = limiter(clock, max_upload_bytes=100, upload_window=300)
    lim.try_start(30)
    clock.now += 10
    lim.try_start(30)
    clock.now += 10
    lim.try_start(30)
    assert lim.try_start(40) == (280.0, UPLOAD_WINDOW)  # only the first 30 bytes have to leave


def test_body_larger_than_the_budget_goes_once_the_window_is_empty(clock):
    lim = limiter(clock, max_upload_bytes=100, upload_window=300)
    assert lim.try_start(150) == (0.0, None)
    assert lim.try_start(150) == (300.0, UPLOAD_WINDOW)
    clock.now += 300
    assert lim.try_start(150) == (0.0, None)


def test_back_off_comes_first_and_can_be_ignored(clock):
    lim = limiter(clock)
    lim.back_off(8)
    assert lim.try_start() == (8.0, BACK_OFF)
    assert lim.requests_in_window() == 0
    assert lim.try_start(honour_back_off=False) == (0.0, None)  # FailFast


def test_transport_pauses_uploads(make_transport, clock):
    t, graph = make_transport(httpx.Response(201, json={}), httpx.Response(201, json={}), ok(),
                              limits=MailboxLimits(max_upload_bytes=100, upload_window=300))
    url = "https://outlook.office.com/api/gv1.0/AttachmentSessions('x')?authtoken=1"
    t.send(GraphRequest("PUT", url, content=b"x" * 60, mailbox=A, auth=False))
    t.send(GraphRequest("PUT", url, content=b"x" * 60, mailbox=A, auth=False))
    assert clock.sleeps == [300.0]
    t.send(GraphRequest("POST", f"/users/{A}/messages", json={"subject": "y" * 200}, mailbox=A))
    assert clock.sleeps == [300.0, 300.0]  # JSON bodies count too
    assert len(graph.requests) == 3


def test_limits_are_validated():
    with pytest.raises(ValueError):
        MailboxLimits(slowdown_from=0)
    with pytest.raises(ValueError):
        MailboxLimits(max_requests=0)
    with pytest.raises(ValueError):
        MailboxLimits(max_upload_bytes=0)


def test_rate_limit_error_is_a_transport_error():
    assert issubclass(errors.RateLimitError, errors.TransportError)
