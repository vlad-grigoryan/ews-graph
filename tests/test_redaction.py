"""P5 (wave-2 review): no URL query string in ewsgraph exceptions, tracebacks or httpx log records."""

import logging
import traceback

import httpx
import pytest

import ewsgraph  # noqa: F401  (installs the httpx filter)
from ewsgraph import errors
from ewsgraph._redaction import redact_url_queries
from ewsgraph.contracts import GraphRequest
from ewsgraph.transport import FailFast, HttpTransport

UPLOAD = "https://outlook.office.com/api/v2.0/Users('x')/Messages('y')/AttachmentSessions('z')?authtoken=eyJSECRET"


class _Provider:
    client_id = "c"
    tenant_id = "t"

    def get_token(self, force_refresh=False, rejected_token=None):
        return "tok"


def _transport(handler):
    return HttpTransport(_Provider(), retry_policy=FailFast(),
                         http_client=httpx.Client(transport=httpx.MockTransport(handler)))


def test_redact_url_queries():
    assert redact_url_queries(f"PUT {UPLOAD} 200") == (
        "PUT https://outlook.office.com/api/v2.0/Users('x')/Messages('y')/AttachmentSessions('z')"
        "?<redacted> 200"
    )
    assert redact_url_queries("no url here?x=1") == "no url here?x=1"


def test_httpx_info_log_has_no_authtoken(caplog):
    t = _transport(lambda r: httpx.Response(200, json={"nextExpectedRanges": []}))
    with caplog.at_level(logging.INFO, logger="httpx"):
        t.send(GraphRequest("PUT", UPLOAD, content=b"abc", auth=False))
    text = "\n".join(r.getMessage() for r in caplog.records)
    assert "HTTP Request" in text and "authtoken" not in text and "<redacted>" in text


def test_graph_filter_query_is_redacted_in_httpx_log(caplog):
    t = _transport(lambda r: httpx.Response(200, json={"value": []}))
    with caplog.at_level(logging.INFO, logger="httpx"):
        params = {"$filter": "from/emailAddress/address eq 'x@y.com'"}
        t.send(GraphRequest("GET", "/users/a@b.com/messages", params=params))
    text = "\n".join(r.getMessage() for r in caplog.records)
    assert "HTTP Request" in text and "emailAddress" not in text and "y.com" not in text


def test_transport_error_traceback_has_no_authtoken():
    def boom(request):
        raise httpx.ConnectError(f"cannot reach {request.url}", request=request)

    t = _transport(boom)
    with pytest.raises(errors.TransportError) as info:
        t.send(GraphRequest("PUT", UPLOAD, content=b"abc", auth=False))
    rendered = "".join(traceback.format_exception(info.value))
    assert "authtoken=" not in rendered and "eyJSECRET" not in rendered
    assert info.value.__cause__.original_type == "ConnectError"
