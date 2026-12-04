"""Raw downloads that Graph cut short and ended with its own error object (tenant, 04.12.2026)."""

import base64
import json

import pytest
from att_support import BASE, data, file_json, saved

from ewsgraph import _download
from ewsgraph.attachments import _api
from ewsgraph.errors import IncompleteDownloadError, TransportError
from ewsgraph.items import Message
from ewsgraph.testing.fixtures import MAILBOX, make_account

ERROR = {"error": {"code": "InternalServerError", "message": "Unable to read data from the transport.",
                   "innerError": {"date": "2026-12-04T06:35:10", "request-id": "6a1c0b2e-0d6d-4c34-9d1e",
                                  "client-request-id": "0b8e1f3c-2f4e-4b8f-8a77-1c34afd6ebfe"}}}
TAIL = json.dumps(ERROR, separators=(",", ":")).encode()
FILE = data(3_000_000)
CUT = FILE[:1_899_916] + TAIL


def _listed(transport, name="big.bin"):
    msg = saved(transport)
    transport.add({"value": [file_json("ATT1", name, contentType="application/octet-stream")]})
    (att,) = msg.attachments
    return att


def _value_gets(transport):
    return [r.path for r in transport.requests if r.path.endswith("/$value")]


def test_appended_error_finds_graph_error_at_the_end():
    assert _download.appended_error(CUT) == ERROR
    assert _download.appended_error(b"\xff\xfe binary" + TAIL) == ERROR  # bytes before need not decode
    spaced = json.dumps(ERROR, indent=2).encode()
    assert _download.appended_error(b"abc" + spaced) == ERROR


@pytest.mark.parametrize("body", [
    FILE,
    b"",
    b"}",
    TAIL + b"\r\n",                               # not at the very end
    TAIL + b"more bytes",
    b'{"error":{"message":"no code"}}',          # not Graph's shape
    b'{"error":{"code":"X"},"value":[]}',        # more than the error key
    b'{"items":[{"error":{"code":"X"}}]}',       # an error object nested in other JSON
    b"x" * 70_000 + b'{"error":{"code":"X","message":"' + b"y" * 70_000 + b'"}}',  # starts too far back
])
def test_appended_error_ignores_other_endings(body):
    assert _download.appended_error(body) is None


def test_cut_file_is_downloaded_again(transport):
    att = _listed(transport)
    transport.add_content(CUT).add_content(FILE)
    assert att.content == FILE
    assert _value_gets(transport) == [BASE + "/ATT1/$value"] * 2


def test_file_cut_every_time_is_read_from_its_content_bytes(transport):
    att = _listed(transport)
    for _ in range(_download.ATTEMPTS):
        transport.add_content(CUT)
    transport.add(file_json("ATT1", "big.bin", contentBytes=base64.b64encode(FILE).decode(),
                            contentId=None, contentLocation=None))
    assert att.content == FILE
    assert len(_value_gets(transport)) == _download.ATTEMPTS
    assert transport.requests[-1].path == BASE + "/ATT1"


def test_file_that_really_ends_with_an_error_object_comes_back_whole(transport):
    """A saved Graph error log, say: the body looks cut every time, contentBytes settle it."""
    real = b"log line\n" + TAIL
    att = _listed(transport, "graph-error.log")
    for _ in range(_download.ATTEMPTS):
        transport.add_content(real)
    transport.add(file_json("ATT1", "graph-error.log", contentBytes=base64.b64encode(real).decode(),
                            contentId=None, contentLocation=None))
    assert att.content == real


def test_attachment_value_cut_every_time_raises(transport):
    msg = saved(transport)
    for _ in range(_download.ATTEMPTS):
        transport.add_content(CUT)
    with pytest.raises(IncompleteDownloadError) as caught:
        _api.get_value(msg, "IT1", what="attachment 'inner.eml'")
    assert isinstance(caught.value, TransportError)
    assert "'inner.eml'" in str(caught.value) and "InternalServerError" in str(caught.value)


def test_message_mime_cut_short_is_downloaded_again(transport):
    msg = Message(account=make_account(transport), id="MSG1", changekey="CK1")
    mime = b"From: <a@example.com>\r\nSubject: s\r\n\r\nbody\r\n"
    transport.add_content(mime[:20] + TAIL).add_content(mime)
    assert msg.mime_content == mime
    assert [r.path for r in transport.requests] == [f"/users/{MAILBOX}/messages/MSG1/$value"] * 2


def test_message_mime_cut_every_time_raises(transport):
    msg = Message(account=make_account(transport), id="MSG1", changekey="CK1")
    for _ in range(_download.ATTEMPTS):
        transport.add_content(b"From: <a@example.com>\r\n" + TAIL)
    with pytest.raises(IncompleteDownloadError):
        msg.mime_content  # noqa: B018
