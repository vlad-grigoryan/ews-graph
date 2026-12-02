"""Wave-2 fix review P5/P6: no hidden retries of non-idempotent requests; redacted Graph error text."""

import traceback

import httpx
import pytest

from ewsgraph import Message, errors
from ewsgraph.account import Account
from ewsgraph.configuration import Configuration
from ewsgraph.contracts import GraphRequest
from ewsgraph.transport import FaultTolerance, HttpTransport


class _Provider:
    client_id = "c"
    tenant_id = "t"

    def get_token(self, force_refresh=False, rejected_token=None):
        return "tok"


def _transport(*responses):
    seen = []
    queue = list(responses)

    def handler(request):
        seen.append(request)
        item = queue.pop(0)
        if isinstance(item, Exception):
            raise item
        return item

    t = HttpTransport(
        _Provider(),
        retry_policy=FaultTolerance(max_wait=60),
        http_client=httpx.Client(transport=httpx.MockTransport(handler)),
        sleep=lambda s: None,
    )
    return t, seen


def _post(t):
    return t.send(GraphRequest("POST", "/users/a@b.com/messages/M1/attachments", json={}, mailbox="a@b.com"))


@pytest.mark.parametrize("status", [408, 500, 502, 503, 504])
def test_post_with_unknown_outcome_is_raised_once_and_marked(status):
    t, seen = _transport(httpx.Response(status, json={"error": {"code": "X", "message": "m"}}))
    with pytest.raises(errors.TransportError) as info:
        _post(t)
    assert len(seen) == 1
    assert info.value.outcome_unknown is True
    assert "may already have processed" in str(info.value)


def test_post_429_is_retried():
    t, seen = _transport(
        httpx.Response(429, headers={"Retry-After": "0"}), httpx.Response(201, json={"id": "A"})
    )
    assert _post(t).json == {"id": "A"}
    assert len(seen) == 2


def test_get_503_is_still_retried():
    t, seen = _transport(
        httpx.Response(503, headers={"Retry-After": "0"}), httpx.Response(200, json={"value": []})
    )
    t.send(GraphRequest("GET", "/users/a@b.com/messages", mailbox="a@b.com"))
    assert len(seen) == 2


def test_post_definite_4xx_is_not_marked_unknown():
    t, seen = _transport(httpx.Response(400, json={"error": {"code": "BadRequest", "message": "no"}}))
    with pytest.raises(errors.ErrorInvalidRequest) as info:
        _post(t)
    assert info.value.outcome_unknown is False and len(seen) == 1


def test_post_read_timeout_is_marked_unknown_and_not_retried():
    t, seen = _transport(httpx.ReadTimeout("timed out"))
    with pytest.raises(errors.TransportError) as info:
        _post(t)
    assert info.value.outcome_unknown is True and len(seen) == 1


def test_post_connect_error_is_retried_because_nothing_was_sent():
    t, seen = _transport(httpx.ConnectError("refused"), httpx.Response(201, json={"id": "A"}))
    assert _post(t).json == {"id": "A"} and len(seen) == 2


def test_sendmail_503_is_sent_once_and_marked():
    busy = {"error": {"code": "ServiceUnavailable", "message": "busy"}}
    t, seen = _transport(httpx.Response(503, json=busy))
    acc = Account("a@b.com", config=Configuration(credentials=_Provider(), transport=t))
    msg = Message(account=acc, subject="hi", to_recipients=["x@y.com"])
    with pytest.raises(errors.TransportError) as info:
        msg.send()
    assert [r.url.path for r in seen] == ["/v1.0/users/a@b.com/sendMail"]
    assert info.value.outcome_unknown is True


def test_graph_error_text_is_redacted_but_body_kept():
    body = {"error": {"code": "BadRequest", "message": "bad link https://x.example/up?token=SECRET"}}
    exc = errors.from_response(400, {}, body)
    rendered = "".join(traceback.format_exception(exc))
    assert "SECRET" not in str(exc) and "SECRET" not in rendered
    assert exc.body["error"]["message"].endswith("token=SECRET")


def test_mark_outcome_unknown_is_idempotent():
    exc = errors.TransportError("boom")
    errors.mark_outcome_unknown(exc, "note")
    errors.mark_outcome_unknown(exc, "note")
    assert str(exc) == "boom (note)" and exc.outcome_unknown


# --- wave-2 review of fix pass 2: F1, F2, F3, L3 -------------------------------------------------


@pytest.mark.parametrize("methods", [{"GET", "POST"}, {"patch"}])
def test_post_or_patch_cannot_be_declared_idempotent(methods):
    with pytest.raises(ValueError):
        HttpTransport(_Provider(), idempotent_methods=methods)


@pytest.mark.parametrize("exc", [httpx.CloseError("closed"), httpx.RemoteProtocolError("bad"),
                                 httpx.ReadError("reset")])
def test_post_network_errors_are_unknown_unless_proven_unsent(exc):
    t, seen = _transport(exc)
    with pytest.raises(errors.TransportError) as info:
        _post(t)
    assert info.value.outcome_unknown is True and len(seen) == 1


@pytest.mark.parametrize("exc", [httpx.ConnectError("refused"), httpx.ConnectTimeout("slow")])
def test_post_unsent_network_errors_are_retried_not_unknown(exc):
    t, seen = _transport(exc, httpx.Response(201, json={"id": "A"}))
    assert _post(t).json == {"id": "A"} and len(seen) == 2


@pytest.mark.parametrize("status", [501, 505, 507, 599])
def test_post_any_5xx_is_unknown(status):
    t, seen = _transport(httpx.Response(status, json={"error": {"code": "X", "message": "m"}}))
    with pytest.raises(errors.TransportError) as info:
        _post(t)
    assert info.value.outcome_unknown is True and len(seen) == 1


def test_missing_permission_helper_keeps_flag_and_redacts():
    from ewsgraph.items._permissions import missing_permission

    exc = errors.ErrorAccessDenied("denied https://x.example/a?token=SECRET", status=403, code="AccessDenied")
    exc.outcome_unknown = True
    mapped = missing_permission(exc, "Mail.Send", "grant it")
    assert isinstance(mapped, errors.MissingPermission) and mapped.outcome_unknown is True
    assert mapped.required == ("Mail.Send",) and mapped.status == 403 and "SECRET" not in str(mapped)


# --- review of fix pass 3: redirects, helper fields ---------------------------------------------


def test_injected_client_with_redirects_never_replays_a_post():
    seen = []

    def handler(request):
        seen.append(str(request.url))
        if request.url.host == "graph.microsoft.com":
            return httpx.Response(307, headers={"Location": "https://other.example/x"})
        raise httpx.ConnectError("unreachable", request=request)  # the redirect hop, if it were followed

    client = httpx.Client(transport=httpx.MockTransport(handler), follow_redirects=True)
    t = HttpTransport(_Provider(), retry_policy=FaultTolerance(max_wait=60), http_client=client,
                      sleep=lambda s: None)
    with pytest.raises(errors.GraphHTTPError) as info:
        _post(t)
    assert seen == ["https://graph.microsoft.com/v1.0/users/a@b.com/messages/M1/attachments"]
    assert info.value.status == 307 and info.value.outcome_unknown is True


def test_get_3xx_is_raised_without_following_and_not_marked():
    t, seen = _transport(httpx.Response(302, headers={"Location": "https://other.example/x"}))
    with pytest.raises(errors.GraphHTTPError) as info:
        t.send(GraphRequest("GET", "/users/a@b.com/messages", mailbox="a@b.com"))
    assert len(seen) == 1 and info.value.status == 302 and info.value.outcome_unknown is False


def test_missing_permission_helper_keeps_every_field():
    from ewsgraph.items._permissions import missing_permission

    body = {"error": {"code": "ErrorAccessDenied", "message": "denied"}}
    exc = errors.ErrorAccessDenied("denied", status=403, code="ErrorAccessDenied", request_id="rid-1",
                                   headers={"request-id": "rid-1"}, body=body)
    mapped = missing_permission(exc, "Mail.ReadWrite", None)
    assert (mapped.status, mapped.code, mapped.request_id) == (403, "ErrorAccessDenied", "rid-1")
    assert mapped.headers == {"request-id": "rid-1"} and mapped.body == body
    assert "Mail.ReadWrite application permission" in mapped.hint and mapped.outcome_unknown is False
