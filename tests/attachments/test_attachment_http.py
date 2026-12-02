"""HTTP level (real HttpTransport over httpx.MockTransport): what the upload session puts on the wire."""

import base64
import json
import logging
import traceback

import httpx
import pytest
from att_support import UPLOAD_URL, data

from ewsgraph.account import Account
from ewsgraph.attachments import FileAttachment
from ewsgraph.attachments._models import PENDING, UNCONFIRMED
from ewsgraph.configuration import Configuration
from ewsgraph.errors import ErrorInvalidRequest, RateLimitError, TransportError, UnconfirmedAttachmentError
from ewsgraph.items import Message
from ewsgraph.transport import FailFast, HttpTransport

MAILBOX = "user@example.com"
GRAPH = "https://graph.microsoft.com/v1.0"


class Tokens:
    client_id = "client"
    tenant_id = "tenant"

    def __init__(self):
        self.calls = 0

    def get_token(self, force_refresh=False, rejected_token=None):
        self.calls += 1
        return "bearer-token"


class Clock:
    def __init__(self):
        self.now = 1000.0

    def __call__(self):
        return self.now

    def sleep(self, seconds):
        self.now += seconds


def _wire(**transport_kw):
    script, seen, tokens = [], [], Tokens()

    def handler(request: httpx.Request) -> httpx.Response:
        seen.append(request)
        answer = script.pop(0)
        if isinstance(answer, Exception):
            raise answer
        return answer

    clock = Clock()
    client = httpx.Client(transport=httpx.MockTransport(handler))
    transport = HttpTransport(tokens, http_client=client, clock=clock, sleep=clock.sleep, **transport_kw)
    account = Account(MAILBOX, config=Configuration(credentials=tokens, transport=transport))
    yield account, script, seen, tokens
    client.close()
    assert script == []


@pytest.fixture
def wire():
    yield from _wire()


@pytest.fixture
def failfast_wire():
    yield from _wire(retry_policy=FailFast())


def test_upload_session_on_the_wire(wire):
    account, script, seen, tokens = wire
    msg = Message(account=account, id="MSG1")
    content = data(3_500_000)
    location = "https://outlook.office.com/api/v2.0/Users('u')/Messages('MSG1')/Attachments('ATT1')"
    script += [
        httpx.Response(201, json={"uploadUrl": UPLOAD_URL, "nextExpectedRanges": ["0-"]}),
        httpx.Response(201, headers={"Location": location}),
    ]
    att = FileAttachment("big.bin", content)
    msg.attach(att)

    create, put = seen
    assert str(create.url) == f"{GRAPH}/users/{MAILBOX}/messages/MSG1/attachments/createUploadSession"
    assert create.headers["Authorization"] == "Bearer bearer-token"
    assert json.loads(create.content)["AttachmentItem"]["size"] == 3_500_000

    assert put.method == "PUT"
    assert str(put.url) == UPLOAD_URL
    assert "Authorization" not in put.headers  # the URL is pre-authenticated and rejects a bearer token
    assert put.headers["Content-Range"] == "bytes 0-3499999/3500000"
    assert put.headers["Content-Length"] == "3500000"
    assert put.headers["Content-Type"] == "application/octet-stream"
    assert put.content == content
    assert tokens.calls == 1  # only the createUploadSession call asked for a token
    assert att.attachment_id == "ATT1"
    limiter = account.transport.limiter(MAILBOX)
    assert limiter.uploaded_in_window() >= 3_500_000  # chunk bytes booked against 150 MB / 5 min


def test_value_of_a_json_attachment_falls_back_to_content_bytes(wire):
    account, script, seen, _ = wire
    msg = Message(account=account, id="MSG1")
    raw = b'{"key": "value"}'
    script += [
        httpx.Response(200, json={"value": [{"@odata.type": "#microsoft.graph.fileAttachment", "id": "A1",
                                             "name": "c.json", "contentType": "application/json"}]}),
        httpx.Response(200, content=raw, headers={"Content-Type": "application/json"}),
        httpx.Response(200, json={"id": "A1", "contentBytes": base64.b64encode(raw).decode()}),
    ]
    (att,) = msg.attachments
    assert att.content == raw
    assert [r.url.path for r in seen] == [
        f"/v1.0/users/{MAILBOX}/messages/MSG1/attachments",
        f"/v1.0/users/{MAILBOX}/messages/MSG1/attachments/A1/$value",
        f"/v1.0/users/{MAILBOX}/messages/MSG1/attachments/A1",
    ]
    assert seen[0].url.params["$select"] == "id,name,contentType,size,isInline,lastModifiedDateTime"


def test_value_of_a_binary_attachment_is_raw(wire):
    account, script, seen, _ = wire
    msg = Message(account=account, id="MSG1")
    raw = bytes(range(256)) * 10
    script += [
        httpx.Response(200, json={"value": [{"@odata.type": "#microsoft.graph.fileAttachment", "id": "A1",
                                             "name": "b.bin", "contentType": "application/octet-stream"}]}),
        httpx.Response(200, content=raw, headers={"Content-Type": "application/octet-stream"}),
    ]
    (att,) = msg.attachments
    assert att.content == raw
    assert len(seen) == 2


# --- P5: the upload URL's authtoken never reaches exception text, tracebacks or logs ------------


def _rendered(exc: BaseException) -> str:
    return str(exc) + "\n" + "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))


def test_upload_failure_text_has_no_authtoken(failfast_wire, caplog):
    """Graph's error message echoes the session URL; ewsgraph's exception must not carry its query."""
    account, script, seen, _ = failfast_wire
    msg = Message(account=account, id="MSG1")
    echo = {"error": {"code": "InvalidRequest", "message": f"Invalid Content-Range for {UPLOAD_URL}"}}
    script += [
        httpx.Response(201, json={"uploadUrl": UPLOAD_URL, "nextExpectedRanges": ["0-"]}),
        httpx.Response(400, json=echo),  # first (non-final) chunk
        httpx.Response(204),  # DELETE uploadUrl
    ]
    att = FileAttachment("big.bin", data(5_000_000))
    with caplog.at_level(logging.DEBUG):
        with pytest.raises(ErrorInvalidRequest) as info:
            msg.attach(att)
    rendered = _rendered(info.value)
    assert "Invalid Content-Range for https://outlook.office.com/" in rendered
    assert "authtoken=" not in rendered and "secret-token" not in rendered
    assert "authtoken=" not in caplog.text and "secret-token" not in caplog.text
    assert att._state == PENDING
    assert [r.method for r in seen] == ["POST", "PUT", "DELETE"]


def test_final_chunk_network_failure_text_has_no_authtoken(failfast_wire, caplog):
    account, script, seen, _ = failfast_wire
    msg = Message(account=account, id="MSG1")
    script += [
        httpx.Response(201, json={"uploadUrl": UPLOAD_URL, "nextExpectedRanges": ["0-"]}),
        httpx.ReadTimeout(f"timed out writing to {UPLOAD_URL}"),  # final chunk
        httpx.Response(404, json={"error": {"code": "NotFound", "message": f"No session at {UPLOAD_URL}"}}),
        httpx.Response(404),  # DELETE uploadUrl
    ]
    att = FileAttachment("big.bin", data(3_500_000))
    with caplog.at_level(logging.DEBUG):
        with pytest.raises(TransportError) as info:
            msg.attach(att)
    rendered = _rendered(info.value)
    assert "ReadTimeout" in rendered
    assert "authtoken=" not in rendered and "secret-token" not in rendered
    assert "authtoken=" not in caplog.text and "secret-token" not in caplog.text
    assert att._state == UNCONFIRMED


# --- P5 (fix pass 2): a POST is not retried after an unknown outcome; the attachment is unconfirmed --


ATTACHMENTS = f"/v1.0/users/{MAILBOX}/messages/MSG1/attachments"
SEND = f"/v1.0/users/{MAILBOX}/messages/MSG1/send"


def _calls(seen):
    return [(r.method, r.url.path) for r in seen]


@pytest.mark.parametrize(
    "failure",
    [
        pytest.param(
            httpx.Response(503, headers={"Retry-After": "1"}, json={"error": {"code": "ServiceUnavailable"}}),
            id="503",
        ),
        pytest.param(httpx.ReadTimeout("timed out"), id="read-timeout"),
    ],
)
def test_post_with_unknown_outcome_is_sent_once_and_unconfirmed(wire, failure):
    account, script, seen, _ = wire  # default policy: the transport would retry if it were allowed to
    msg = Message(account=account, id="MSG1")
    att = FileAttachment("a.txt", b"hello")
    script.append(failure)
    with pytest.raises(TransportError) as info:
        msg.attach(att)
    assert info.value.outcome_unknown is True
    assert _calls(seen) == [("POST", ATTACHMENTS)]  # exactly one POST
    assert att._state == UNCONFIRMED

    seen.clear()
    with pytest.raises(UnconfirmedAttachmentError) as refused:
        msg.send()
    assert refused.value.attachments == ("a.txt",) and refused.value.item_id == "MSG1"
    assert seen == []  # neither uploaded again nor sent


def test_post_throttled_past_the_budget_is_pending_and_resent(wire):
    """429 is the one outcome Graph did not process: giving up on it leaves the attachment pending."""
    account, script, seen, _ = wire
    msg = Message(account=account, id="MSG1")
    att = FileAttachment("a.txt", b"hello")
    script.append(httpx.Response(429, headers={"Retry-After": "3600"}))  # over the 60 s budget
    with pytest.raises(RateLimitError):
        msg.attach(att)
    assert _calls(seen) == [("POST", ATTACHMENTS)]
    assert att._state == PENDING

    seen.clear()
    script += [httpx.Response(201, json={"id": "ATT1"}), httpx.Response(202)]
    msg.send()
    assert _calls(seen) == [("POST", ATTACHMENTS), ("POST", SEND)]
    assert att.attachment_id == "ATT1"


def test_create_session_with_unknown_outcome_is_pending(wire):
    """Only the PUT carrying the last byte creates the attachment: a session with no bytes cannot."""
    account, script, seen, _ = wire
    msg = Message(account=account, id="MSG1")
    att = FileAttachment("big.bin", data(3_500_000))
    script.append(httpx.Response(503, json={"error": {"code": "ServiceUnavailable"}}))
    with pytest.raises(TransportError) as info:
        msg.attach(att)
    assert info.value.outcome_unknown is True
    assert _calls(seen) == [("POST", ATTACHMENTS + "/createUploadSession")]
    assert att._state == PENDING

    seen.clear()
    location = "https://outlook.office.com/api/v2.0/Users('u')/Messages('MSG1')/Attachments('ATT1')"
    script += [
        httpx.Response(201, json={"uploadUrl": UPLOAD_URL, "nextExpectedRanges": ["0-"]}),
        httpx.Response(201, headers={"Location": location}),
        httpx.Response(202),
    ]
    msg.send()
    assert [m for m, _ in _calls(seen)] == ["POST", "PUT", "POST"]
    assert att.attachment_id == "ATT1"
