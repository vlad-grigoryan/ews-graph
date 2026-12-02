"""HttpTransport over httpx.MockTransport: URLs, auth, bodies, error mapping, retries, back-off."""

from __future__ import annotations

import json
import ssl

import httpx
import pytest

from ewsgraph import Configuration, errors
from ewsgraph.contracts import GRAPH_V1, BaseTransport, GraphRequest, Transport
from ewsgraph.transport import DEFAULT_MAX_WAIT, FailFast, FaultTolerance, HttpTransport
from ewsgraph.transport.http import MAX_RETRIES
from ewsgraph.transport.retry import backoff_delay

MB = "user@example.com"


def ok(body=None, **kw) -> httpx.Response:
    return httpx.Response(200, json={} if body is None else body, **kw)


def status(code: int, retry_after: str | None = None, body=None) -> httpx.Response:
    headers = {"Retry-After": retry_after} if retry_after is not None else {}
    if body is None:
        body = {"error": {"code": f"Code{code}", "message": "nope", "innerError": {"request-id": "rid"}}}
    return httpx.Response(code, headers=headers, json=body)


def raises(exc_type, cause: BaseException | None = None):
    def handler(request: httpx.Request) -> httpx.Response:
        if cause is None:
            raise exc_type("simulated", request=request)
        raise exc_type("simulated", request=request) from cause

    return handler


def get(path=f"/users/{MB}/messages", **kw) -> GraphRequest:
    kw.setdefault("mailbox", MB)
    return GraphRequest("GET", path, **kw)


def post(path=f"/users/{MB}/sendMail", **kw) -> GraphRequest:
    kw.setdefault("mailbox", MB)
    kw.setdefault("json", {"message": {"subject": "hi"}})
    return GraphRequest("POST", path, **kw)


# --- contract ----------------------------------------------------------------------------------


def test_is_a_contract_transport(make_transport):
    t, _ = make_transport()
    assert isinstance(t, BaseTransport) and isinstance(t, Transport)
    assert t.base_url == GRAPH_V1 and t.max_connections == 4


def test_configuration_builds_http_transport(tokens):
    policy = FaultTolerance(max_wait=10)
    config = Configuration(credentials=tokens, retry_policy=policy, max_connections=2)
    t = config.transport
    assert isinstance(t, HttpTransport)
    assert t.token_provider is tokens and t.retry_policy is policy and t.max_connections == 2
    t.close()


def test_max_connections_validated(tokens):
    with pytest.warns(UserWarning, match="lowered to 4"), HttpTransport(tokens, max_connections=10) as t:
        assert t.max_connections == 4
    with pytest.raises(ValueError):
        HttpTransport(tokens, max_connections=0)


def test_close_only_closes_own_client(tokens):
    own = HttpTransport(tokens)
    own.close()
    assert own.http_client.is_closed
    injected = httpx.Client()
    with HttpTransport(tokens, http_client=injected):
        pass
    assert not injected.is_closed
    injected.close()


# --- URLs, headers, bodies ---------------------------------------------------------------------


def test_get_relative_path_with_bearer_and_json(make_transport):
    t, graph = make_transport(ok({"value": [{"id": "1"}]}, headers={"request-id": "r1"}))
    resp = t.send(get(params={"$top": "10"}))
    assert resp.status == 200 and resp.json == {"value": [{"id": "1"}]} and resp.content == b""
    assert resp.headers["Request-Id"] == "r1"  # case-insensitive mapping
    req = graph.requests[0]
    assert str(req.url) == f"{GRAPH_V1}/users/{MB}/messages?$top=10"
    assert req.headers["Authorization"] == "Bearer t1"
    assert req.headers["client-request-id"]


def test_query_params_are_odata_friendly(make_transport):
    t, graph = make_transport(ok())
    t.send(get(params={
        "$filter": "receivedDateTime ge 2026-01-01T00:00:00Z and from/emailAddress/address eq 'a+b@x.com'",
        "$select": "subject,isRead",
        "$search": '"a&b=c#d"',
    }))
    raw = graph.requests[0].url.raw_path.decode()
    assert "$filter=receivedDateTime%20ge%202026-01-01T00:00:00Z%20and%20from/emailAddress/address" in raw
    assert "'a%2Bb@x.com'" in raw  # '+' must not turn into a space
    assert "$select=subject,isRead" in raw
    assert "$search=%22a%26b%3Dc%23d%22" in raw
    assert dict(graph.requests[0].url.params) == {
        "$filter": "receivedDateTime ge 2026-01-01T00:00:00Z and from/emailAddress/address eq 'a+b@x.com'",
        "$select": "subject,isRead",
        "$search": '"a&b=c#d"',
    }


@pytest.mark.parametrize("url,auth", [
    ("https://graph.microsoft.com/v1.0/users/u@x.com/messages?%24skiptoken=Z%3d%3d&$top=10&$select=a,b",
     True),
    ("https://outlook.office.com/api/gv1.0/users('a')/messages('AAMk=')/AttachmentSessions('x')?authtoken=e.y-J_",
     False),
])
def test_absolute_url_used_verbatim(make_transport, url, auth):
    t, graph = make_transport(ok())
    t.send(GraphRequest("GET", url, mailbox=MB, auth=auth))
    assert str(graph.requests[0].url) == url


def test_absolute_url_with_params_is_rejected(make_transport):
    t, graph = make_transport()
    with pytest.raises(ValueError, match="absolute URL"):
        t.send(GraphRequest("GET", "https://graph.microsoft.com/v1.0/me", params={"$top": "1"}))
    assert graph.requests == []


def test_paginate_follows_next_link_over_http(make_transport):
    next_link = f"{GRAPH_V1}/users/{MB}/messages?%24skiptoken=abc%3D%3D"
    t, graph = make_transport(
        ok({"value": [{"id": 1}], "@odata.nextLink": next_link}), ok({"value": [{"id": 2}]})
    )
    assert [m["id"] for m in t.paginate(get(params={"$top": "1"}))] == [1, 2]
    assert str(graph.requests[1].url) == next_link
    assert graph.requests[1].headers["Authorization"] == "Bearer t1"  # a normal nextLink gets the token


# --- where the bearer token may go (P7) --------------------------------------------------------


@pytest.mark.parametrize("url", [
    "http://graph.microsoft.com/v1.0/me/messages",  # cleartext
    "HTTP://GRAPH.MICROSOFT.COM/v1.0/me/messages",
    "https://evil.example/v1.0/me/messages",  # foreign host
    "https://graph.microsoft.com.evil.example/v1.0/me",
    "https://graph.microsoft.com@evil.example/v1.0/me",  # userinfo trick: the host is evil.example
    "https://graph.microsoft.com:8443/v1.0/me",  # same host, other port
    "https://outlook.office.com/api/gv1.0/AttachmentSessions('x')?authtoken=1",  # needs auth=False
])
def test_token_is_never_sent_to_another_origin(make_transport, tokens, url):
    t, graph = make_transport(ok())
    with pytest.raises(ValueError, match="Refusing to send the bearer token") as info:
        t.send(GraphRequest("GET", url, mailbox=MB))
    assert graph.requests == [] and tokens.calls == []  # nothing sent, no token even requested
    assert "authtoken" not in str(info.value)


@pytest.mark.parametrize("url", [
    "https://GRAPH.Microsoft.COM/v1.0/me/messages",  # host case does not matter
    "HTTPS://graph.microsoft.com/v1.0/me/messages",
    "https://graph.microsoft.com:443/v1.0/me/messages",  # explicit default port
])
def test_token_goes_to_variants_of_the_graph_host(make_transport, url):
    t, graph = make_transport(ok())
    t.send(GraphRequest("GET", url, mailbox=MB))
    assert graph.requests[0].headers["Authorization"] == "Bearer t1"


def test_foreign_next_link_is_refused_before_the_next_page(make_transport, tokens):
    t, graph = make_transport(ok({"value": [{"id": 1}], "@odata.nextLink": "https://evil.example/next"}))
    pages = t.paginate(get())
    assert next(pages) == {"id": 1}
    with pytest.raises(ValueError, match="bearer token"):
        next(pages)
    assert len(graph.requests) == 1 and tokens.calls == [False]


def test_auth_false_may_go_anywhere(make_transport, tokens):
    t, graph = make_transport(httpx.Response(201, json={}), httpx.Response(201, json={}))
    t.send(GraphRequest("PUT", "http://upload.example/x?authtoken=1", content=b"x", auth=False))
    t.send(GraphRequest("PUT", "https://outlook.office.com/up?authtoken=1", content=b"x", auth=False))
    assert len(graph.requests) == 2 and tokens.calls == []
    assert all("authorization" not in r.headers for r in graph.requests)


def test_custom_base_url_is_the_token_origin(make_transport):
    base = "https://graph.microsoft.us/v1.0"  # a national cloud
    t, graph = make_transport(ok(), ok(), base_url=base)
    t.send(get())
    t.send(GraphRequest("GET", f"{base}/users/{MB}/messages?$skiptoken=x", mailbox=MB))
    assert [str(r.url).split("?")[0] for r in graph.requests] == [f"{base}/users/{MB}/messages"] * 2
    with pytest.raises(ValueError, match=r"https://graph\.microsoft\.us "):
        t.send(GraphRequest("GET", f"{GRAPH_V1}/me", mailbox=MB))


@pytest.mark.parametrize("base", ["http://graph.microsoft.com/v1.0", "graph.microsoft.com/v1.0", "https://"])
def test_base_url_must_be_https(tokens, base):
    with pytest.raises(ValueError, match="base_url"):
        HttpTransport(tokens, base_url=base)


def test_auth_false_sends_no_authorization(make_transport, tokens):
    seen: list[httpx.Request] = []
    client = httpx.Client(  # even a client-level default Authorization must not reach an upload URL
        headers={"Authorization": "Bearer leaked"},
        transport=httpx.MockTransport(lambda r: seen.append(r) or httpx.Response(201, json={})),
    )
    t, _ = make_transport(http_client=client)
    upload = "https://outlook.office.com/api/gv1.0/AttachmentSessions('x')?authtoken=abc"
    headers = {"Authorization": "Bearer caller", "Content-Range": "bytes 0-3/4"}
    t.send(GraphRequest("PUT", upload, content=b"0123", headers=headers, mailbox=MB, auth=False))
    assert "authorization" not in seen[0].headers
    assert seen[0].headers["Content-Range"] == "bytes 0-3/4" and seen[0].content == b"0123"
    assert tokens.calls == []  # no token was even requested


def test_json_body_is_encoded_and_content_type_set(make_transport):
    t, graph = make_transport(httpx.Response(202))
    resp = t.send(post(json={"message": {"subject": "Привет"}, "saveToSentItems": True}))
    req = graph.requests[0]
    assert req.headers["Content-Type"] == "application/json"
    assert json.loads(req.content) == {"message": {"subject": "Привет"}, "saveToSentItems": True}
    assert resp.status == 202 and resp.json is None and resp.content == b""


def test_caller_content_type_wins_for_raw_content(make_transport):
    t, graph = make_transport(ok())
    headers = {"content-type": "text/plain"}
    t.send(GraphRequest("POST", f"/users/{MB}/messages", content=b"MIME", headers=headers, mailbox=MB))
    assert graph.requests[0].headers["Content-Type"] == "text/plain"
    assert graph.requests[0].headers.get_list("content-type") == ["text/plain"]


def test_json_and_content_together_rejected(make_transport):
    t, _ = make_transport()
    with pytest.raises(ValueError):
        t.send(GraphRequest("POST", "/x", json={}, content=b"x"))


def test_non_json_body_goes_to_content(make_transport):
    t, _ = make_transport(
        httpx.Response(200, content=b"From: a\r\n\r\nbody", headers={"Content-Type": "message/rfc822"}),
        httpx.Response(200, content=b"not json", headers={"Content-Type": "application/json"}),
    )
    mime = t.send(get(f"/users/{MB}/messages/1/$value"))
    assert mime.json is None and mime.content == b"From: a\r\n\r\nbody"
    broken = t.send(get())
    assert broken.json is None and broken.content == b"not json"


# --- error mapping -----------------------------------------------------------------------------


@pytest.mark.parametrize("code,cls", [
    (400, errors.ErrorInvalidRequest), (403, errors.ErrorAccessDenied), (404, errors.ErrorItemNotFound),
    (409, errors.GraphHTTPError), (500, errors.ErrorInternalServerError),
])
def test_error_mapping(make_transport, code, cls):
    t, graph = make_transport(status(code))
    with pytest.raises(cls) as info:
        t.send(get())
    assert type(info.value) is cls
    assert info.value.status == code and info.value.code == f"Code{code}" and info.value.request_id == "rid"
    assert len(graph.requests) == 1  # never retried


def test_error_with_text_body(make_transport):
    t, _ = make_transport(httpx.Response(400, content=b"Bad Request", headers={"Content-Type": "text/html"}))
    with pytest.raises(errors.ErrorInvalidRequest) as info:
        t.send(get())
    assert info.value.body == "Bad Request"


# --- 401 -----------------------------------------------------------------------------------------


@pytest.mark.parametrize("policy", [None, FailFast()])
def test_401_refreshes_token_once(make_transport, tokens, policy):
    t, graph = make_transport(status(401), ok(), retry_policy=policy)
    assert t.send(post()).status == 200
    assert [r.headers["Authorization"] for r in graph.requests] == ["Bearer t1", "Bearer t2"]
    assert tokens.calls.count(True) == 1


def test_second_401_raises(make_transport, tokens, clock):
    t, graph = make_transport(status(401), status(401))
    with pytest.raises(errors.UnauthorizedError):
        t.send(get())
    assert len(graph.requests) == 2 and tokens.calls.count(True) == 1 and clock.sleeps == []


class NewTokens:
    """TokenProvider with the wave-2 signature: records which token each forced refresh rejected."""

    client_id = tenant_id = None

    def __init__(self, plain=("t1",)):
        self.plain = list(plain)  # tokens handed out by successive non-forced calls
        self.rejected: list[str | None] = []

    def get_token(self, force_refresh: bool = False, rejected_token: str | None = None) -> str:
        if force_refresh:
            self.rejected.append(rejected_token)
            self.plain = [f"fresh{len(self.rejected)}"]  # cached from now on
            return self.plain[0]
        return self.plain.pop(0) if len(self.plain) > 1 else self.plain[0]


def test_401_passes_the_rejected_token_to_new_style_providers(make_transport):
    provider = NewTokens()
    t, graph = make_transport(status(401), ok(), token_provider=provider)
    assert t.send(get()).status == 200
    assert provider.rejected == ["t1"]
    assert [r.headers["Authorization"] for r in graph.requests] == ["Bearer t1", "Bearer fresh1"]


def test_rejected_token_is_the_one_that_attempt_sent(make_transport):
    # The cache rotated between attempts: the 401 is about "b", not about the first token "a".
    provider = NewTokens(plain=("a", "b"))
    t, graph = make_transport(status(429, retry_after="1"), status(401), ok(), token_provider=provider)
    t.send(get())
    assert [r.headers["Authorization"] for r in graph.requests] == ["Bearer a", "Bearer b", "Bearer fresh1"]
    assert provider.rejected == ["b"]


def test_keyword_only_and_kwargs_providers_get_the_rejected_token(make_transport):
    seen = []

    class KeywordOnly:
        client_id = tenant_id = None

        def get_token(self, *, force_refresh=False, rejected_token=None):
            seen.append(("kw", force_refresh, rejected_token))
            return "k"

    class Kwargs:
        client_id = tenant_id = None

        def get_token(self, force_refresh=False, **kw):
            seen.append(("var", force_refresh, kw.get("rejected_token")))
            return "v"

    for provider in (KeywordOnly(), Kwargs()):
        t, _ = make_transport(status(401), ok(), token_provider=provider)
        t.send(get())
    assert seen == [("kw", False, None), ("kw", True, "k"), ("var", False, None), ("var", True, "v")]


def test_old_style_provider_is_refreshed_without_the_keyword(make_transport, tokens):
    # conftest.Tokens.get_token(force_refresh=False) would raise TypeError on rejected_token=.
    t, graph = make_transport(status(401), ok())
    assert t.send(get()).status == 200
    assert tokens.calls == [False, True]
    assert [r.headers["Authorization"] for r in graph.requests] == ["Bearer t1", "Bearer t2"]


def test_signature_is_checked_once_per_provider(make_transport, monkeypatch):
    import ewsgraph.transport.http as http_module

    checked = []
    real = http_module.inspect.signature
    monkeypatch.setattr(http_module.inspect, "signature", lambda f: checked.append(f) or real(f))
    provider = NewTokens()
    t, _ = make_transport(status(401), ok(), status(401), ok(), status(401), ok(), token_provider=provider)
    t.send(get())
    t.send(get())
    assert len(checked) == 1 and provider.rejected == ["t1", "fresh1"]
    t.token_provider = other = NewTokens(plain=("o1",))  # a different provider is checked afresh
    t.send(get())
    assert len(checked) == 2 and other.rejected == ["o1"]


def test_401_without_auth_is_not_refreshed(make_transport, tokens):
    t, graph = make_transport(status(401))
    with pytest.raises(errors.UnauthorizedError):
        t.send(GraphRequest("PUT", "https://upload.example/x?authtoken=1", content=b"x", auth=False))
    assert len(graph.requests) == 1 and tokens.calls == []


# --- 429 / 503 / back-off ----------------------------------------------------------------------


@pytest.mark.parametrize("code", [429, 503])
def test_retry_after_is_honoured_exactly(make_transport, clock, code):
    t, graph = make_transport(status(code, retry_after="7"), ok({"value": []}))
    assert t.send(get()).json == {"value": []}
    assert clock.sleeps == [7.0] and len(graph.requests) == 2


def test_throttled_post_is_retried(make_transport, clock):
    # A 429 means Graph refused the request: resending a sendMail cannot deliver it twice.
    t, graph = make_transport(status(429, retry_after="2"), httpx.Response(202))
    assert t.send(post()).status == 202
    assert clock.sleeps == [2.0] and len(graph.requests) == 2


def test_exponential_backoff_with_jitter_without_retry_after(make_transport, clock):
    t, _ = make_transport(status(429), status(429), status(503), ok(), rng=lambda: 0.5)
    t.send(get())
    # base 2: ceilings 2, 4, 8; equal jitter at rng=0.5 -> 3/4 of each ceiling
    assert clock.sleeps == [1.5, 3.0, 6.0]


def test_backoff_delay_bounds():
    for retry in range(12):
        ceiling = min(60.0, 2.0 * 2**retry)
        low = backoff_delay(retry, base=2.0, cap=60.0, rng=lambda: 0.0)
        high = backoff_delay(retry, base=2.0, cap=60.0, rng=lambda: 0.999999)
        assert low == ceiling / 2
        assert ceiling / 2 < high <= ceiling
    assert backoff_delay(10_000, base=2.0, cap=60.0, rng=lambda: 0.0) == 30.0  # no overflow


def test_policy_backoff_parameters_are_used(make_transport, clock):
    t, _ = make_transport(status(429), status(429), ok(),
                          retry_policy=FaultTolerance(max_wait=100, backoff_base=10, backoff_cap=15))
    t.send(get())
    assert clock.sleeps == [5.0, 7.5]  # ceilings 10 and min(15, 20)


def test_retry_after_above_max_wait_raises_without_sleeping(make_transport, clock):
    t, graph = make_transport(status(429, retry_after="120"), retry_policy=FaultTolerance(max_wait=60))
    with pytest.raises(errors.RateLimitError) as info:
        t.send(get())
    assert clock.sleeps == [] and len(graph.requests) == 1
    assert info.value.wait == 120.0
    assert isinstance(info.value.last_error, errors.ErrorServerBusy)
    assert info.value.last_error.back_off == 120.0


def test_total_wait_is_bounded_by_max_wait(make_transport, clock):
    t, graph = make_transport(*[status(429, retry_after="25") for _ in range(3)],
                              retry_policy=FaultTolerance(max_wait=60))
    with pytest.raises(errors.RateLimitError):
        t.send(get())
    assert clock.sleeps == [25.0, 25.0] and sum(clock.sleeps) <= 60 and len(graph.requests) == 3


def test_failfast_does_not_retry(make_transport, clock):
    t, graph = make_transport(status(429, retry_after="1"), retry_policy=FailFast())
    with pytest.raises(errors.ErrorServerBusy) as info:
        t.send(get())
    assert info.value.back_off == 1.0
    assert clock.sleeps == [] and len(graph.requests) == 1


def test_default_policy_is_bounded_fault_tolerance(make_transport, clock):
    t, _ = make_transport(status(429, retry_after="5"), ok())
    assert isinstance(t.retry_policy, FaultTolerance) and t.retry_policy.max_wait == DEFAULT_MAX_WAIT == 60
    t.send(get())
    assert clock.sleeps == [5.0]


def test_exchangelib_style_policy_is_duck_typed(make_transport, clock):
    class ForeignFaultTolerance:  # what exchangelib.protocol.FaultTolerance exposes
        fail_fast = False
        max_wait = 30

    class ForeignFailFast:  # exchangelib's FailFast has no max_wait
        fail_fast = True

    t, _ = make_transport(status(429, retry_after="3"), ok(), retry_policy=ForeignFaultTolerance())
    t.send(get())
    assert clock.sleeps == [3.0]
    t2, _ = make_transport(status(429, retry_after="3"), retry_policy=ForeignFailFast())
    with pytest.raises(errors.ErrorServerBusy):
        t2.send(get())


def test_retry_after_zero_cannot_loop_forever(make_transport):
    t, graph = make_transport(*[status(429, retry_after="0") for _ in range(MAX_RETRIES + 1)])
    with pytest.raises(errors.RateLimitError):
        t.send(get())
    assert len(graph.requests) == MAX_RETRIES + 1


def test_retry_after_is_shared_by_the_mailbox(make_transport, clock):
    observed = []
    t, graph = make_transport(status(429, retry_after="8"), ok(), ok(), ok())

    def sleep(seconds):
        observed.append((t.limiter(MB).blocked_for(), t.limiter("other@example.com").blocked_for()))
        clock.sleep(seconds)

    t._sleep = sleep
    t.send(get())
    assert observed == [(8.0, 0.0)]  # while one request waits, the whole mailbox is held back

    t.limiter(MB).back_off(4)  # as if another thread just got "Retry-After: 4"
    t.send(get())
    assert clock.sleeps == [8.0, 4.0]
    t.send(get(mailbox="other@example.com"))  # other mailboxes are not held back
    assert clock.sleeps == [8.0, 4.0]


def test_shared_back_off_counts_against_max_wait(make_transport, clock):
    t, graph = make_transport(retry_policy=FaultTolerance(max_wait=5))
    t.limiter(MB).back_off(30)
    with pytest.raises(errors.RateLimitError):
        t.send(get())
    assert graph.requests == [] and clock.sleeps == []


def test_failfast_ignores_shared_back_off(make_transport, clock):
    t, _ = make_transport(ok(), retry_policy=FailFast())
    t.limiter(MB).back_off(30)
    t.send(get())
    assert clock.sleeps == []


# --- 502/504 and network errors: idempotency ---------------------------------------------------


@pytest.mark.parametrize("code", [502, 504])
def test_gateway_errors_retry_idempotent_requests_only(make_transport, clock, code):
    t, graph = make_transport(status(code), ok())
    t.send(get())
    assert len(graph.requests) == 2 and clock.sleeps == [1.0]

    t2, graph2 = make_transport(status(code))
    with pytest.raises(errors.GraphHTTPError) as info:
        t2.send(post())
    assert info.value.status == code and len(graph2.requests) == 1


def test_gateway_retry_after_is_honoured(make_transport, clock):
    t, _ = make_transport(status(504, retry_after="3"), ok())
    t.send(GraphRequest("DELETE", f"/users/{MB}/messages/1", mailbox=MB))
    assert clock.sleeps == [3.0]


@pytest.mark.parametrize("exc", [httpx.ConnectError, httpx.ConnectTimeout, httpx.PoolTimeout])
def test_not_sent_network_errors_retry_any_method(make_transport, clock, exc):
    t, graph = make_transport(raises(exc), httpx.Response(202))
    assert t.send(post()).status == 202
    assert len(graph.requests) == 2 and clock.sleeps == [1.0]


@pytest.mark.parametrize("exc", [httpx.ReadTimeout, httpx.WriteTimeout, httpx.ReadError,
                                 httpx.RemoteProtocolError])
def test_maybe_sent_network_errors_retry_idempotent_only(make_transport, exc):
    t, graph = make_transport(raises(exc), ok())
    assert t.send(get()).status == 200 and len(graph.requests) == 2

    t2, graph2 = make_transport(raises(exc))
    with pytest.raises(errors.TransportError, match="not idempotent") as info:
        t2.send(post())
    assert (info.value.__cause__.original_type == exc.__name__) and len(graph2.requests) == 1


def test_network_error_under_failfast(make_transport, clock):
    t, graph = make_transport(raises(httpx.ConnectError), retry_policy=FailFast())
    with pytest.raises(errors.TransportError) as info:
        t.send(get())
    assert not isinstance(info.value, errors.GraphHTTPError)
    assert len(graph.requests) == 1 and clock.sleeps == []


def test_tls_certificate_failure_is_not_retried(make_transport):
    t, graph = make_transport(raises(httpx.ConnectError, ssl.SSLCertVerificationError("self-signed")))
    with pytest.raises(errors.TransportError):
        t.send(get())
    assert len(graph.requests) == 1


def test_network_outage_ends_in_rate_limit_error(make_transport, clock):
    t, _ = make_transport(*[raises(httpx.ConnectError) for _ in range(10)],
                          retry_policy=FaultTolerance(max_wait=10))
    with pytest.raises(errors.RateLimitError) as info:
        t.send(get())
    assert clock.sleeps == [1.0, 2.0, 4.0] and sum(clock.sleeps) <= 10
    assert isinstance(info.value.last_error, errors.TransportError)


def test_object_without_policy_attributes_means_failfast(make_transport):
    t, _ = make_transport(retry_policy=object())
    assert t._fail_fast and t._max_wait == 0


# --- a body that does not decode (Graph 500 with Content-Encoding: gzip over plain text, 12.11.2026)


class _Stream(httpx.SyncByteStream):
    def __init__(self, body: bytes):
        self.body = body

    def __iter__(self):
        yield self.body


def _not_gzip(code: int) -> httpx.Response:
    body = b'{"error":{"code":"InternalServerError","message":"Unable to read response from downstream"}}'
    return httpx.Response(code, headers={"Content-Encoding": "gzip", "Content-Type": "application/json"},
                          stream=_Stream(body))


def test_error_body_that_does_not_decode_keeps_the_status(make_transport, clock):
    t, graph = make_transport(_not_gzip(500))
    with pytest.raises(errors.GraphHTTPError) as info:
        t.send(get())
    assert info.value.status == 500 and len(graph.requests) == 1  # as any 500: not retried

    t2, graph2 = make_transport(_not_gzip(503), ok({"value": []}))
    assert t2.send(get()).json == {"value": []}  # a 503 GET is retried as usual
    assert len(graph2.requests) == 2

    t3, _ = make_transport(_not_gzip(500))
    with pytest.raises(errors.GraphHTTPError) as info:
        t3.send(post())
    assert info.value.status == 500 and info.value.outcome_unknown


def test_success_body_that_does_not_decode_is_a_lost_answer(make_transport):
    t, graph = make_transport(_not_gzip(200), ok({"value": []}))
    assert t.send(get()).json == {"value": []}
    assert len(graph.requests) == 2

    t2, _ = make_transport(_not_gzip(201))
    with pytest.raises(errors.TransportError, match="not idempotent") as info:
        t2.send(post())
    assert info.value.outcome_unknown


def test_a_post_marked_idempotent_is_retried_like_a_get(make_transport):
    # a $batch of GETs (ewsgraph._bulk) reads only: a 503 may be retried
    t, graph = make_transport(status(503), ok({"responses": []}))
    assert t.send(post("/$batch", json={"requests": []}, idempotent=True)).json == {"responses": []}
    assert len(graph.requests) == 2
    t2, graph2 = make_transport(status(503))
    with pytest.raises(errors.GraphHTTPError) as info:
        t2.send(post("/$batch", json={"requests": []}))
    assert info.value.outcome_unknown and len(graph2.requests) == 1
