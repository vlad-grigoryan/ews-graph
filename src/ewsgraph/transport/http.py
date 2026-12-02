"""HttpTransport: Graph calls over a synchronous httpx.Client.

One ``send()`` runs this loop (PLAN.md, "Лимиты Graph и что делает библиотека"):

1. Before anything else: build the URL. With ``auth=True`` the URL must be https on the host (and
   port) of ``base_url``, else ``ValueError``: the bearer token never goes anywhere else, and no token
   is even requested. ``auth=False`` requests (pre-authenticated upload URLs) are not restricted.
2. Per attempt, in this order:
   a. take this transport's local cap (only when ``max_connections`` < 4), then one of the 4 slots
      of the mailbox semaphore shared by every transport of the process (``limits.SHARED_LIMITERS``);
   b. get the token;
   c. ``MailboxLimiter.try_start``: under the limiter lock either record the start (now) and its
      upload bytes, or return a wait (Retry-After back-off another request received, FaultTolerance
      only; upload window; request window). On a wait: sleep, get the token again, decide again.
      Once recorded, the request is dispatched at once: nothing that waits lies in between;
   d. HTTP exchange; the slots are released before any retry wait.
3. 2xx -> GraphResponse. Otherwise decide whether to retry (table below), or raise
   ``errors.from_response(...)``. ``RateLimitError`` once the retry budget (``max_wait``) is spent.

What is retried. "Not processed" outcomes are retried for every method; outcomes that leave it
unknown whether Graph acted (a sent POST /sendMail may have been delivered) only for idempotent
methods, so a mail or an attachment is never created twice behind the caller's back. A
non-idempotent request with such an outcome is raised at once with ``outcome_unknown = True``
(``errors.mark_outcome_unknown``). 503 counts as "unknown" since the wave-2 fix review: a gateway
can answer 503 after the backend acted, so only 429 is trusted as "Graph did not process it":

=============================================  =====================  ===================
outcome                                        GET/HEAD/OPTIONS/      POST/PATCH
                                               PUT/DELETE
=============================================  =====================  ===================
401 (auth=True)                                refresh token, once    refresh token, once
429 (throttled: not processed)                 retry                  retry
408, any 5xx (outcome unknown)                 retry 502/503/504      raise, outcome_unknown
3xx (redirects are never followed)             raise                  raise, outcome_unknown
connect error/timeout, pool timeout (not sent) retry                  retry
any other network error (may have been sent)  retry read/write/drop  raise, outcome_unknown
TLS certificate failure, other 4xx             raise                  raise
=============================================  =====================  ===================

The wait is ``Retry-After`` exactly when Graph sends one, else exponential back-off with jitter
(``retry.backoff_delay``). The 401 refresh is not a back-off and happens under ``FailFast`` too:
the transport calls ``get_token(force_refresh=True, rejected_token=<the token that attempt sent>)``
once, or ``get_token(force_refresh=True)`` for a provider whose ``get_token`` has no
``rejected_token`` parameter (checked once per provider).
"""

from __future__ import annotations

import inspect
import json as jsonlib
import logging
import random
import ssl
import threading
import time
import uuid
import warnings
from collections.abc import Callable, Iterable
from contextlib import ExitStack
from typing import Any
from urllib.parse import quote

import httpx

from .. import errors
from .._redaction import SanitizedCause, redact_url_queries
from ..contracts import GRAPH_V1, MAX_CONCURRENT_PER_MAILBOX, BaseTransport, GraphRequest, GraphResponse
from .limits import (
    BACK_OFF,
    SHARED_LIMITERS,
    LimiterRegistry,
    MailboxLimiter,
    MailboxLimits,
    normalize_mailbox,
)
from .retry import backoff_delay, resolve_policy

__all__ = ["DEFAULT_TIMEOUT", "IDEMPOTENT_METHODS", "HttpTransport"]

log = logging.getLogger("ewsgraph.transport")

IDEMPOTENT_METHODS = frozenset({"GET", "HEAD", "OPTIONS", "PUT", "DELETE"})
DEFAULT_TIMEOUT = 120.0  # seconds, exchangelib's Protocol.TIMEOUT; large pages can take a while
MAX_RETRIES = 50  # safety net against a server that keeps answering "Retry-After: 0"

_NOT_SENT = (httpx.ConnectError, httpx.ConnectTimeout, httpx.PoolTimeout)
_MAYBE_SENT = (httpx.ReadTimeout, httpx.WriteTimeout, httpx.ReadError, httpx.WriteError,
               httpx.RemoteProtocolError)
_KEY_SAFE = "$"
_VALUE_SAFE = "$'(),:/@!*"  # OData punctuation stays readable; space -> %20, '+' -> %2B, '&' '=' '#' escaped
_HTTPS_PORT = 443


class HttpTransport(BaseTransport):
    """``contracts.Transport`` for Microsoft Graph.

    Default retry policy (``retry_policy=None``): ``FaultTolerance(max_wait=60)``, unlike
    exchangelib's ``FailFast``. EWS in Exchange Online mostly slowed down an over-eager client;
    Graph answers 429 instead, routinely and with short Retry-After values. With FailFast a script
    that ran fine on EWS would fail on its first throttle after the import swap. 60 s covers the
    usual short throttles and network blips, yet a dead network or a long throttle still fails
    within a minute instead of hanging. Pass ``FailFast()`` or ``FaultTolerance(max_wait=3600)``
    to choose otherwise.

    Limits are shared: every transport of the process that uses the same app (tenant_id +
    client_id of the token provider) for the same mailbox draws from one ``MailboxLimiter`` in
    ``limits.SHARED_LIMITERS`` (identity and lifetime: see ``ewsgraph.transport.limits``). A
    ``max_connections`` below 4 is this transport's own cap on top of the shared 4.

    ``base_url`` must be https; bearer tokens are sent only to its scheme, host and port.

    Keyword-only extras for tests and custom stacks: ``timeout``, ``limits`` (``MailboxLimits``),
    ``idempotent_methods``, ``sleep``, ``clock`` (monotonic seconds), ``rng`` (floats in [0, 1)).
    Passing ``limits`` or ``clock`` gives the transport a private ``LimiterRegistry``: its windows
    are not combined with those of other transports. An injected ``http_client`` is used as is and
    not closed by ``close()``.
    """

    def __init__(
        self,
        token_provider: Any,
        *,
        retry_policy: Any = None,
        max_connections: int = MAX_CONCURRENT_PER_MAILBOX,
        base_url: str = GRAPH_V1,
        http_client: httpx.Client | None = None,
        timeout: float | httpx.Timeout = DEFAULT_TIMEOUT,
        limits: MailboxLimits | None = None,
        idempotent_methods: Iterable[str] = IDEMPOTENT_METHODS,
        sleep: Callable[[float], None] = time.sleep,
        clock: Callable[[], float] | None = None,
        rng: Callable[[], float] = random.random,
    ):
        if max_connections is None:
            max_connections = MAX_CONCURRENT_PER_MAILBOX
        if max_connections < 1:
            raise ValueError("max_connections must be >= 1")
        if max_connections > MAX_CONCURRENT_PER_MAILBOX:
            warnings.warn(
                f"max_connections={max_connections} lowered to {MAX_CONCURRENT_PER_MAILBOX}: "
                "Graph allows 4 concurrent requests per mailbox.",
                stacklevel=2,
            )
            max_connections = MAX_CONCURRENT_PER_MAILBOX
        self.token_provider = token_provider
        policy, self._fail_fast, self._max_wait, self._backoff_base, self._backoff_cap = resolve_policy(
            retry_policy
        )
        self.retry_policy = policy
        self.max_connections = max_connections
        self.base_url = (base_url or GRAPH_V1).rstrip("/")
        self._token_origin = _https_origin(self.base_url)
        if limits is None and clock is None:
            self.limiter_registry = SHARED_LIMITERS
        else:
            self.limiter_registry = LimiterRegistry(limits, clock=clock or time.monotonic)
        self.limits = self.limiter_registry.limits
        self._idempotent = frozenset(m.upper() for m in idempotent_methods)
        unsafe = self._idempotent & {"POST", "PATCH"}
        if unsafe:
            raise ValueError(
                f"idempotent_methods must not contain {sorted(unsafe)}: a non-idempotent request is "
                "never retried after an unknown outcome (Transport contract), so it could create a "
                "mail or an attachment twice"
            )
        self._sleep = sleep
        self._rng = rng
        self._owns_client = http_client is None
        if http_client is None:
            http_client = httpx.Client(
                timeout=timeout, follow_redirects=False, headers={"User-Agent": _user_agent()}
            )
        self.http_client = http_client
        self._caps: dict[str, threading.BoundedSemaphore] = {}
        self._caps_lock = threading.Lock()
        self._rejected_kw: tuple[Any, bool] | None = None  # (provider, get_token takes rejected_token)

    # --- public ---------------------------------------------------------------------------------

    def send(self, request: GraphRequest) -> GraphResponse:
        method = request.method.upper()
        url = self._url(request)
        if request.auth:
            self._check_token_destination(url)
        body, content_type = _encode_body(request)
        limiter = self.limiter(request.mailbox)
        cap = self._local_cap(request.mailbox) if limiter is not None else None
        idempotent = method in self._idempotent if request.idempotent is None else request.idempotent
        client_request_id = str(uuid.uuid4())
        budget = _WaitBudget(self._max_wait, request)
        fresh_token: str | None = None  # set by the 401 refresh; otherwise ask the provider per attempt
        refreshed = False
        retries = 0

        while True:
            try:
                response, sent_token = self._attempt(
                    request, method, url, body, content_type, client_request_id, limiter, cap,
                    fresh_token, budget,
                )
            except httpx.TransportError as exc:
                cause = SanitizedCause(exc)  # the raw httpx exception may carry the URL query
                error = errors.TransportError(f"{method} {_redact(url)} failed: {cause}")
                error.__cause__ = cause
                if self._fail_fast or not _network_retryable(exc, idempotent):
                    # Unknown unless the error proves the request never left (wave-2 review F2).
                    if not idempotent and not isinstance(exc, _NOT_SENT):
                        error = errors.TransportError(
                            f"{error} (not retried: {method} is not idempotent and Graph may already "
                            "have processed it)"
                        )
                        error.outcome_unknown = True
                    raise error from cause
                delay = self._backoff(retries)
                budget.charge(delay, error, why="network error")
                log.warning("%s %s: %s; retrying in %.1fs", method, _redact(url), type(exc).__name__, delay)
                self._sleep(delay)
                retries += 1
                continue

            if 200 <= response.status_code < 300:
                return _graph_response(response)

            status = response.status_code
            error = errors.from_response(status, response.headers, _error_body(response))
            if status == 401 and request.auth and not refreshed:
                refreshed = True
                log.info("Graph answered 401; refreshing the token and retrying once")
                fresh_token = self._refresh_token(sent_token)
                continue
            if self._fail_fast or not _status_retryable(status, idempotent):
                if not idempotent and _unknown_status(status):
                    errors.mark_outcome_unknown(
                        error, f"{method} is not idempotent and Graph may already have processed it"
                    )
                raise error
            retry_after = errors.parse_retry_after(response.headers)
            delay = retry_after if retry_after is not None else self._backoff(retries)
            budget.charge(delay, error, why=f"HTTP {status}")
            if retries >= MAX_RETRIES:
                raise errors.RateLimitError(
                    f"Gave up after {retries} retries of {method} {_redact(url)}",
                    wait=delay,
                    last_error=error,
                ) from error
            if retry_after is not None and limiter is not None:
                limiter.back_off(retry_after)
            log.warning("Graph answered %s to %s %s; retrying in %.1fs", status, method, _redact(url), delay)
            if delay > 0:
                self._sleep(delay)
            retries += 1

    def limiter(self, mailbox: str | None) -> MailboxLimiter | None:
        """The (shared) limiter of a mailbox, created on first use; None for tenant-level calls."""
        if not mailbox or not normalize_mailbox(mailbox):
            return None
        return self.limiter_registry.get(self.token_provider, mailbox)

    def close(self) -> None:
        if self._owns_client:
            self.http_client.close()

    def __enter__(self) -> HttpTransport:
        return self

    def __exit__(self, *exc_info: object) -> None:
        self.close()

    def __repr__(self) -> str:
        return f"HttpTransport(base_url={self.base_url!r}, retry_policy={self.retry_policy!r})"

    # --- internals ------------------------------------------------------------------------------

    def _attempt(
        self,
        request: GraphRequest,
        method: str,
        url: str,
        body: bytes | None,
        content_type: str | None,
        client_request_id: str,
        limiter: MailboxLimiter | None,
        cap: threading.BoundedSemaphore | None,
        fresh_token: str | None,
        budget: _WaitBudget,
    ) -> tuple[httpx.Response, str | None]:
        """One HTTP exchange. Returns the response and the token it carried (None for auth=False)."""
        req = self.http_client.build_request(
            method, url, content=body, headers=self._headers(request, content_type, client_request_id)
        )
        if not request.auth:
            req.headers.pop("Authorization", None)  # a client-level default must not leak either
        nbytes = len(body) if body else 0
        with ExitStack() as slots:
            if cap is not None:  # local cap first: never hold a shared slot while waiting for our own
                slots.enter_context(cap)
            if limiter is not None:
                slots.enter_context(limiter.semaphore)
            while True:
                token: str | None = None
                if request.auth:
                    token = fresh_token or self.token_provider.get_token()
                    req.headers["Authorization"] = f"Bearer {token}"
                if limiter is None:
                    break
                wait, reason = limiter.try_start(nbytes, honour_back_off=not self._fail_fast)
                if wait <= 0:
                    break  # recorded at the current clock time
                if reason == BACK_OFF:
                    budget.charge(wait, None, why="mailbox is backing off")
                    log.warning("%s is backing off at Graph's request: %.1fs", request.mailbox, wait)
                else:
                    log.debug("pacing: waiting %.3fs (%s)", wait, reason)
                self._sleep(wait)  # nothing booked: after waking up, the decision is taken again
            # Dispatch right after the start was recorded. Residual window (see limits): the time
            # until the bytes reach Graph (thread scheduling, connection pool, TLS, network).
            response = self.http_client.send(req, auth=None, follow_redirects=False, stream=True)
            return _read(response, req), token

    def _local_cap(self, mailbox: str | None) -> threading.BoundedSemaphore | None:
        """This transport's own per-mailbox cap when max_connections is below the shared 4."""
        if not mailbox or self.max_connections >= MAX_CONCURRENT_PER_MAILBOX:
            return None
        key = normalize_mailbox(mailbox)
        with self._caps_lock:
            cap = self._caps.get(key)
            if cap is None:
                cap = self._caps[key] = threading.BoundedSemaphore(self.max_connections)
            return cap

    def _refresh_token(self, rejected: str | None) -> str:
        provider = self.token_provider
        if rejected is not None and self._accepts_rejected_token(provider):
            return provider.get_token(force_refresh=True, rejected_token=rejected)
        return provider.get_token(force_refresh=True)

    def _accepts_rejected_token(self, provider: Any) -> bool:
        cached = self._rejected_kw
        if cached is not None and cached[0] is provider:
            return cached[1]
        accepts = _accepts_keyword(provider.get_token, "rejected_token")
        self._rejected_kw = (provider, accepts)
        return accepts

    def _check_token_destination(self, url: str) -> None:
        try:
            origin = _origin(httpx.URL(url))
        except httpx.InvalidURL as exc:
            raise ValueError(f"Invalid URL {_redact(url)!r}: {redact_url_queries(str(exc))}") from None
        if origin != self._token_origin:
            _, host, port = self._token_origin
            where = host if port == _HTTPS_PORT else f"{host}:{port}"
            raise ValueError(
                f"Refusing to send the bearer token to {_redact(url)}: auth=True requests go only to "
                f"https://{where} (the base_url host). A pre-authenticated URL, such as an upload "
                "session, takes auth=False."
            )

    def _url(self, request: GraphRequest) -> str:
        path = request.path
        if _is_absolute(path):
            if request.params:
                raise ValueError(
                    "GraphRequest with an absolute URL must have empty params: the URL "
                    "(an @odata.nextLink or upload URL) already carries them and is used verbatim."
                )
            return path
        if not path.startswith("/"):
            path = "/" + path
        url = self.base_url + path
        if request.params:
            query = "&".join(
                f"{quote(str(k), safe=_KEY_SAFE)}={quote(str(v), safe=_VALUE_SAFE)}"
                for k, v in request.params.items()
            )
            url += ("&" if "?" in path else "?") + query
        return url

    def _headers(
        self, request: GraphRequest, content_type: str | None, client_request_id: str
    ) -> httpx.Headers:
        headers = httpx.Headers({"client-request-id": client_request_id})  # same id across retries
        if content_type:
            headers["Content-Type"] = content_type
        for key, value in request.headers.items():  # caller headers win (case-insensitive)...
            if key.lower() != "authorization":  # ...except Authorization, which the transport owns
                headers[key] = value
        return headers

    def _backoff(self, retry: int) -> float:
        return backoff_delay(retry, base=self._backoff_base, cap=self._backoff_cap, rng=self._rng)


class _WaitBudget:
    """Total time one send() spends waiting for retries and shared back-offs, bounded by max_wait.

    Pacing waits (request and upload windows) are not charged: they are not retries.
    """

    def __init__(self, max_wait: float, request: GraphRequest):
        self.max_wait = max_wait
        self.request = request
        self.waited = 0.0

    def charge(self, delay: float, error: Exception | None, *, why: str) -> None:
        """Book ``delay`` before sleeping it, or raise RateLimitError if it does not fit."""
        if self.waited + delay > self.max_wait:
            raise errors.RateLimitError(
                f"{self.request.method} {_redact(self.request.path)}: {why}, would wait {delay:.1f}s "
                f"more after {self.waited:.1f}s; retry policy allows {self.max_wait:g}s in total",
                wait=delay,
                last_error=error,
            ) from error
        self.waited += delay


def _is_absolute(path: str) -> bool:
    head = path[:8].lower()
    return head.startswith(("https://", "http://"))


def _origin(url: httpx.URL) -> tuple[str, str, int | None]:
    """(scheme, host, port) with httpx's normalisation: lower-case host, default port explicit."""
    port = url.port
    if port is None and url.scheme == "https":
        port = _HTTPS_PORT
    return url.scheme, url.host, port


def _https_origin(base_url: str) -> tuple[str, str, int | None]:
    try:
        origin = _origin(httpx.URL(base_url))
    except httpx.InvalidURL as exc:
        raise ValueError(f"base_url {base_url!r} is not a valid URL: {exc}") from exc
    if origin[0] != "https" or not origin[1]:
        raise ValueError(f"base_url must be an https URL with a host, not {base_url!r}")
    return origin


def _accepts_keyword(func: Callable[..., Any], name: str) -> bool:
    try:
        params = inspect.signature(func).parameters.values()
    except (TypeError, ValueError):  # not introspectable (some builtins): call the old way
        return False
    for param in params:
        if param.kind is inspect.Parameter.VAR_KEYWORD:
            return True
        if param.name == name and param.kind in (
            inspect.Parameter.POSITIONAL_OR_KEYWORD,
            inspect.Parameter.KEYWORD_ONLY,
        ):
            return True
    return False


def _unknown_status(status: int) -> bool:
    """Statuses after which Graph may already have acted: 408, every 5xx (wave-2 review F3), and 3xx,
    since redirects are never followed and nothing says what the first endpoint did."""
    return status == 408 or 300 <= status <= 399 or 500 <= status <= 599



def _status_retryable(status: int, idempotent: bool) -> bool:
    if status == 429:
        return True  # throttled before processing: safe for every method
    if status in (502, 503, 504):
        return idempotent
    return False


def _read(response: httpx.Response, request: httpx.Request) -> httpx.Response:
    """Read the body. One that does not decode keeps the status, without the body.

    Graph has answered a 500 ("Unable to read response from downstream server") with
    Content-Encoding: gzip over a body that was not compressed (tenant, 12.11.2026): httpx then
    raises DecodingError, which is not an httpx.TransportError, and the status was lost. A 2xx
    whose body does not decode is a lost answer: raised as the ReadError a broken read would be.
    """
    try:
        response.read()
        return response
    except httpx.DecodingError as exc:
        response.close()
        log.warning("Graph answered %s with a body that does not decode (%s); body dropped",
                    response.status_code, exc)
        if 200 <= response.status_code < 300:
            raise httpx.ReadError(f"HTTP {response.status_code} body does not decode: {exc}",
                                  request=request) from exc
        dropped = ("content-encoding", "content-length")
        headers = [(k, v) for k, v in response.headers.multi_items() if k.lower() not in dropped]
        return httpx.Response(response.status_code, headers=headers, content=b"", request=request)


def _network_retryable(exc: httpx.TransportError, idempotent: bool) -> bool:
    if _caused_by(exc, ssl.SSLCertVerificationError):
        return False  # a bad certificate does not fix itself
    if isinstance(exc, _NOT_SENT):
        return True
    if isinstance(exc, _MAYBE_SENT):
        return idempotent
    return False


def _caused_by(exc: BaseException, kind: type[BaseException]) -> bool:
    seen: set[int] = set()
    current: BaseException | None = exc
    while current is not None and id(current) not in seen:
        if isinstance(current, kind):
            return True
        seen.add(id(current))
        current = current.__cause__ or current.__context__
    return False


def _encode_body(request: GraphRequest) -> tuple[bytes | None, str | None]:
    if request.json is not None and request.content is not None:
        raise ValueError("GraphRequest has both json and content; send one body")
    if request.json is not None:
        data = jsonlib.dumps(request.json, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        return data, "application/json"
    if request.content is not None:
        return bytes(request.content), None
    return None, None


def _is_json(response: httpx.Response) -> bool:
    return "json" in response.headers.get("content-type", "").lower()


def _graph_response(response: httpx.Response) -> GraphResponse:
    raw = response.content
    if raw and _is_json(response):
        try:
            return GraphResponse(response.status_code, response.headers, jsonlib.loads(raw), b"")
        except ValueError:
            pass  # declared JSON but is not: hand over the bytes
    return GraphResponse(response.status_code, response.headers, None, raw)


def _error_body(response: httpx.Response) -> Any:
    raw = response.content
    if not raw:
        return None
    if _is_json(response):
        try:
            return jsonlib.loads(raw)
        except ValueError:
            pass
    return response.text


def _redact(url: str) -> str:
    """Drop the query from logged URLs: upload-session URLs carry a bearer-like ``authtoken``."""
    return url.split("?", 1)[0]


def _user_agent() -> str:
    try:
        from importlib.metadata import version

        return f"ewsgraph/{version('ewsgraph')}"
    except Exception:  # not installed as a distribution (e.g. run from a source tree)
        return "ewsgraph"
