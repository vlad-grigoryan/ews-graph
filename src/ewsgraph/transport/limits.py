"""Per-mailbox client-side limits (PLAN.md, "Лимиты Graph и что делает библиотека").

Microsoft's Outlook limits are per app + mailbox: 4 concurrent requests, 10 000 requests per
10 minutes, 150 MB uploaded per 5 minutes. A ``MailboxLimiter`` keeps one mailbox under all three so
Graph has less reason to answer 429. It never sleeps itself: ``try_start()`` returns how long the
caller must wait, which keeps the clock and sleep injectable and lets the caller wait without
holding a lock.

Accounting at dispatch
----------------------
``try_start()`` is the only place a request is counted. Under the limiter lock it reads the clock,
drops what has left the windows and decides:

* the request may start now: its start time (= now) and body bytes are recorded and the caller
  dispatches it immediately after the lock is released, with nothing that waits in between;
* or it may not: the wait is returned and nothing is recorded. The caller sleeps without the lock
  and asks again, so a late wake-up is simply decided again at the time it really happens.

No future slot is ever booked. Time spent waiting for the semaphore, for a slow token or for an
oversleeping thread is therefore never counted as if the request had started earlier. Check and
record are one critical section, so concurrent callers cannot both pass a check that only one of
them fits: the recorded starts never hold more than ``max_requests`` in any ``request_window``.

Residual window: the recorded start is when the decision was taken, not when Graph sees the request.
Between the two lie thread scheduling, httpx's connection pool (possibly a TCP + TLS handshake) and
the network, typically well under a second. A request recorded at ``r`` that reaches Graph at
``r + d`` leaves the client's window ``d`` seconds before it leaves Graph's, so a burst held at the
hard stop can be ahead of Graph's count by the requests started in the last ``d`` seconds. Steady
load does not get there (the slowdown settles around 90 % of the limit); a burst that does gets a
429 with Retry-After, which the transport honours.

Request window, smooth slowdown
-------------------------------
Below ``slowdown_from * max_requests`` requests in the window there is no delay. Above it,
consecutive request starts are spaced by

    spacing = 2 * (window / max_requests) * (n - soft) / (max_requests - soft)

which grows linearly from 0 at the soft threshold. Halfway between the soft threshold and the limit
(9 000 with the defaults) the spacing equals ``window / max_requests``, the sustainable rate, so a
steady load settles there. A burst that still reaches ``max_requests`` waits until the oldest
request leaves the window (hard stop).

Upload window
-------------
Request bodies are counted in bytes. A body that does not fit waits (nothing recorded) until enough
earlier bytes leave the window. A single body larger than the whole budget is let through once the
window is empty, otherwise it could never be sent.

Sharing: ``LimiterRegistry``
----------------------------
Graph counts per app + mailbox, not per client object, so every transport of the process that talks
to one mailbox with one app must draw from one budget. ``SHARED_LIMITERS`` is the process-wide
registry every ``HttpTransport`` uses by default (a transport built with its own ``limits`` or
``clock``, both test and custom-stack knobs, gets a private registry with the same rules instead).

Identity. ``registry.get(token_provider, mailbox)`` returns one ``MailboxLimiter`` per key:

1. ``(tenant_id, client_id, mailbox)`` when the provider's ``tenant_id`` and ``client_id`` are both
   non-empty strings. All three are compared stripped and lower-cased (tenant and client ids are
   GUIDs or domain names; SMTP addresses are case-insensitive in practice). Two credential objects
   for the same app and tenant therefore share, whatever their type.
2. Otherwise the provider object itself, plus the mailbox:
   * hashable and weak-referenceable providers are keys of a ``weakref.WeakKeyDictionary``, i.e.
     compared with ``hash``/``==``, so providers that compare equal share;
   * any other provider is keyed by ``id(provider)``, and the entry holds a strong reference to the
     provider so that the id cannot be reused by a different object while the entry exists.

Lifetime. Entries of kind 1 live as long as the registry (``SHARED_LIMITERS``: the whole process);
they are never evicted. Entries keyed weakly by the provider live as long as the provider object
and are dropped by the garbage collector after it. Entries keyed by ``id()`` live as long as the
registry and keep their provider alive. Memory per limiter is bounded: the request deque never holds
more than ``max_requests`` start times and both windows are pruned on every use.

The shared limiter enforces Graph's fixed limits (``MailboxLimits()``, 4 concurrent requests). A
transport with a lower ``max_connections`` adds its own local cap on top (see ``HttpTransport``).
The httpx client is not shared.
"""

from __future__ import annotations

import threading
import time
import weakref
from collections import deque
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from ..contracts import MAX_CONCURRENT_PER_MAILBOX

__all__ = [
    "BACK_OFF",
    "REQUEST_WINDOW",
    "SHARED_LIMITERS",
    "UPLOAD_WINDOW",
    "LimiterRegistry",
    "MailboxLimiter",
    "MailboxLimits",
    "normalize_mailbox",
]

# Reasons try_start() gives for a wait.
BACK_OFF = "back-off"
UPLOAD_WINDOW = "upload window"
REQUEST_WINDOW = "request window"


@dataclass(frozen=True)
class MailboxLimits:
    """Budgets per mailbox. Defaults are Microsoft's published Outlook limits."""

    max_requests: int = 10_000
    request_window: float = 600.0
    slowdown_from: float = 0.8  # fraction of max_requests where pacing starts
    max_upload_bytes: int = 150_000_000  # "150 MB": the decimal reading is the safer one
    upload_window: float = 300.0

    def __post_init__(self) -> None:
        if self.max_requests < 1 or self.request_window <= 0:
            raise ValueError("max_requests must be >= 1 and request_window > 0")
        if not 0 < self.slowdown_from <= 1:
            raise ValueError("slowdown_from must be in (0, 1]")
        if self.max_upload_bytes < 1 or self.upload_window <= 0:
            raise ValueError("max_upload_bytes must be >= 1 and upload_window > 0")


def normalize_mailbox(mailbox: str) -> str:
    """Key of a mailbox in limiters and caps: stripped and lower-cased."""
    return mailbox.strip().lower()


class MailboxLimiter:
    """State for one mailbox (one app). Thread-safe."""

    def __init__(
        self,
        limits: MailboxLimits | None = None,
        *,
        max_connections: int = MAX_CONCURRENT_PER_MAILBOX,
        clock: Callable[[], float] = time.monotonic,
    ):
        self.limits = limits or MailboxLimits()
        self.max_connections = max_connections
        self.semaphore = threading.BoundedSemaphore(max_connections)
        self._clock = clock
        self._lock = threading.Lock()
        self._starts: deque[float] = deque()  # recorded start times, ascending
        self._last_start = float("-inf")
        self._uploads: deque[tuple[float, int]] = deque()  # (start time, body bytes), ascending
        self._upload_total = 0
        self._blocked_until = float("-inf")

    # --- request + upload windows ---------------------------------------------------------------

    def try_start(self, body_bytes: int = 0, *, honour_back_off: bool = True) -> tuple[float, str | None]:
        """Decide whether one request with a body of ``body_bytes`` may start now; if so, record it.

        Returns ``(0.0, None)`` when the start was recorded at the current clock time: dispatch the
        request immediately. Otherwise ``(wait, reason)`` with ``wait > 0`` and ``reason`` one of
        ``BACK_OFF``, ``UPLOAD_WINDOW``, ``REQUEST_WINDOW``; nothing was recorded. Sleep ``wait``
        seconds (without holding anything the decision needs) and call again.
        ``honour_back_off=False`` ignores the shared Retry-After back-off (``FailFast``).
        """
        with self._lock:
            now = self._clock()
            self._prune(now)
            if honour_back_off and self._blocked_until > now:
                return self._blocked_until - now, BACK_OFF
            if body_bytes > 0:
                wait = self._upload_wait(now, body_bytes)
                if wait > 0:
                    return wait, UPLOAD_WINDOW
            wait = self._request_wait(now)
            if wait > 0:
                return wait, REQUEST_WINDOW
            self._record(now, body_bytes)
            return 0.0, None

    def requests_in_window(self) -> int:
        with self._lock:
            self._prune(self._clock())
            return len(self._starts)

    def starts_in_window(self) -> tuple[float, ...]:
        """Recorded start times still inside the request window, oldest first."""
        with self._lock:
            self._prune(self._clock())
            return tuple(self._starts)

    def uploaded_in_window(self) -> int:
        with self._lock:
            self._prune(self._clock())
            return self._upload_total

    def _record(self, now: float, body_bytes: int) -> None:
        # Called with the lock held, by try_start only.
        self._starts.append(now)
        self._last_start = now
        if body_bytes > 0:
            self._uploads.append((now, body_bytes))
            self._upload_total += body_bytes

    def _request_wait(self, now: float) -> float:
        lim = self.limits
        n = len(self._starts)  # starts in (now - window, now] after _prune
        wait = self._last_start + self._spacing(n) - now
        if n >= lim.max_requests:
            # Hard stop: wait until enough of the window has expired that this start is number
            # max_requests. With the window pruned, n == max_requests here and this is the oldest.
            wait = max(wait, self._starts[n - lim.max_requests] + lim.request_window - now)
        return wait

    def _spacing(self, n: int) -> float:
        lim = self.limits
        soft = lim.slowdown_from * lim.max_requests
        if n < soft or lim.max_requests <= soft:
            return 0.0
        return 2 * (lim.request_window / lim.max_requests) * (n - soft) / (lim.max_requests - soft)

    def _upload_wait(self, now: float, size: int) -> float:
        lim = self.limits
        if not self._uploads or self._upload_total + size <= lim.max_upload_bytes:
            return 0.0
        must_free = self._upload_total + size - lim.max_upload_bytes
        freed = 0
        for start, nbytes in self._uploads:
            freed += nbytes
            if freed >= must_free:
                return start + lim.upload_window - now
        # Even an empty window cannot hold this body: let it through once the window is empty.
        return self._uploads[-1][0] + lim.upload_window - now

    def _prune(self, now: float) -> None:
        lim = self.limits
        while self._starts and self._starts[0] + lim.request_window <= now:
            self._starts.popleft()
        while self._uploads and self._uploads[0][0] + lim.upload_window <= now:
            self._upload_total -= self._uploads.popleft()[1]

    # --- shared server back-off -----------------------------------------------------------------

    def back_off(self, seconds: float) -> None:
        """Graph asked one request on this mailbox to wait: hold back the others until then too."""
        with self._lock:
            self._blocked_until = max(self._blocked_until, self._clock() + seconds)

    def blocked_for(self) -> float:
        """Seconds left of the shared back-off (0 when none)."""
        with self._lock:
            return max(0.0, self._blocked_until - self._clock())


class LimiterRegistry:
    """Hands out one ``MailboxLimiter`` per (credential identity, mailbox). Thread-safe.

    Identity and lifetime of the entries are defined in the module docstring.
    """

    def __init__(self, limits: MailboxLimits | None = None, *, clock: Callable[[], float] = time.monotonic):
        self.limits = limits or MailboxLimits()
        self.clock = clock
        self._lock = threading.Lock()
        self._by_ids: dict[tuple[str, str, str], MailboxLimiter] = {}
        self._by_provider: weakref.WeakKeyDictionary[Any, dict[str, MailboxLimiter]] = (
            weakref.WeakKeyDictionary()
        )
        self._by_object_id: dict[int, tuple[Any, dict[str, MailboxLimiter]]] = {}

    def get(self, token_provider: Any, mailbox: str) -> MailboxLimiter:
        """The limiter of ``mailbox`` for the app behind ``token_provider`` (created on first use)."""
        box = normalize_mailbox(mailbox)
        if not box:
            raise ValueError("mailbox must be a non-empty SMTP address")
        ids = _credential_ids(token_provider)
        with self._lock:
            if ids is not None:
                key = (*ids, box)
                limiter = self._by_ids.get(key)
                if limiter is None:
                    limiter = self._by_ids[key] = self._new()
                return limiter
            table = self._provider_table(token_provider)
            limiter = table.get(box)
            if limiter is None:
                limiter = table[box] = self._new()
            return limiter

    def _provider_table(self, provider: Any) -> dict[str, MailboxLimiter]:
        # Called with the lock held.
        if _weak_keyable(provider):
            table = self._by_provider.get(provider)
            if table is None:
                table = self._by_provider[provider] = {}
            return table
        entry = self._by_object_id.get(id(provider))
        # The entry holds the provider strongly, so its id() cannot be another object's; `is` guards it.
        if entry is None or entry[0] is not provider:
            entry = self._by_object_id[id(provider)] = (provider, {})
        return entry[1]

    def _new(self) -> MailboxLimiter:
        return MailboxLimiter(self.limits, max_connections=MAX_CONCURRENT_PER_MAILBOX, clock=self.clock)


def _credential_ids(provider: Any) -> tuple[str, str] | None:
    tenant = getattr(provider, "tenant_id", None)
    client = getattr(provider, "client_id", None)
    if not (isinstance(tenant, str) and isinstance(client, str)):
        return None
    tenant, client = tenant.strip().lower(), client.strip().lower()
    if not tenant or not client:
        return None
    return tenant, client


def _weak_keyable(obj: Any) -> bool:
    try:
        hash(obj)
        weakref.ref(obj)
    except TypeError:
        return False
    return True


SHARED_LIMITERS = LimiterRegistry()
"""Process-wide registry: Graph's fixed limits on the real monotonic clock."""
