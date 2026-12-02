"""upload(item, attachments): POST under 3 MB, upload session above, and the failure policy."""

import base64
import traceback

import pytest
from att_support import BASE, UPLOAD_URL, UPLOAD_URL_2, data, saved, unsaved

from ewsgraph.attachments import (
    CHUNK_SIZE,
    SESSION_THRESHOLD,
    AttachmentId,
    FileAttachment,
    ItemAttachment,
    upload,
)
from ewsgraph.attachments._models import ATTACHED, PENDING, UNCONFIRMED
from ewsgraph.errors import (
    ErrorInternalServerError,
    ErrorInvalidRequest,
    ErrorItemNotFound,
    EwsGraphError,
    GraphHTTPError,
    MissingPermission,
    RateLimitError,
    TransportError,
    UnconfirmedAttachmentError,
)
from ewsgraph.fields import EWSDateTime
from ewsgraph.testing.fixtures import MAILBOX


def _puts(transport):
    return [r for r in transport.requests if r.method == "PUT"]


def _ranges(transport):
    return [r.headers["Content-Range"] for r in _puts(transport)]


def _calls(transport):
    return [(r.method, r.path) for r in transport.requests]


# --- small: one POST ----------------------------------------------------------------------------


def test_1kb_is_one_post_with_base64(transport):
    msg = saved(transport)
    att = FileAttachment("note.txt", data(1024))
    transport.add({"id": "ATT1", "size": 1180, "lastModifiedDateTime": "2026-11-08T10:00:00Z"}, status=201)
    upload(msg, [att])
    (request,) = transport.requests
    assert (request.method, request.path, request.mailbox, request.auth) == ("POST", BASE, MAILBOX, True)
    assert request.json == {
        "@odata.type": "#microsoft.graph.fileAttachment",
        "name": "note.txt",
        "contentType": "text/plain",
        "contentBytes": base64.b64encode(data(1024)).decode(),
        "isInline": False,
    }
    assert att.attachment_id == "ATT1" and isinstance(att.attachment_id, AttachmentId)
    assert att.attachment_id.id == "ATT1"
    assert att.size == 1180
    assert att.last_modified_time == EWSDateTime.from_string("2026-11-08T10:00:00Z")
    assert att.parent_item is msg
    assert msg._attachment_state().items == [att]  # registered without reading Graph's list


def test_2_9mb_is_still_one_post(transport):
    msg = saved(transport)
    content = data(2_900_000)
    transport.add({"id": "ATT1"}, status=201)
    upload(msg, [FileAttachment("scan.pdf", content)])
    (request,) = transport.requests
    assert request.path == BASE
    assert len(request.json["contentBytes"]) == 3_866_668
    assert base64.b64decode(request.json["contentBytes"]) == content


def test_session_threshold_boundary(transport):
    msg = saved(transport)
    transport.add({"id": "SMALL"}, status=201)
    upload(msg, [FileAttachment("just-under.bin", data(SESSION_THRESHOLD - 1))])
    assert _calls(transport) == [("POST", BASE)]

    transport.session().created("BIG")
    upload(msg, [FileAttachment("at-threshold.bin", data(SESSION_THRESHOLD))])
    assert _calls(transport)[1:] == [("POST", BASE + "/createUploadSession"), ("PUT", UPLOAD_URL)]
    assert _ranges(transport) == ["bytes 0-2999999/3000000"]


def test_post_2xx_without_id_is_unconfirmed(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add({}, status=201)
    with pytest.raises(UnconfirmedAttachmentError) as info:
        upload(msg, [att])
    assert info.value.attachments == ("a.txt",) and info.value.item_id == "MSG1"
    assert att.attachment_id is None and att._state == UNCONFIRMED
    with pytest.raises(UnconfirmedAttachmentError):
        msg._attachments_to_send()  # never uploaded twice behind the caller's back


# --- large: upload session ----------------------------------------------------------------------


def test_10mb_upload_session_byte_exact(transport):
    msg = saved(transport)
    content = data(10_000_000)
    att = FileAttachment("video.bin", content)
    transport.session().accepted(3_932_160).accepted(7_864_320).created("ATT-BIG")
    upload(msg, [att])

    create = transport.requests[0]
    assert (create.method, create.path, create.mailbox) == ("POST", BASE + "/createUploadSession", MAILBOX)
    assert create.json == {
        "AttachmentItem": {
            "attachmentType": "file",
            "name": "video.bin",
            "size": 10_000_000,
            "contentType": "application/octet-stream",
            "isInline": False,
        }
    }
    puts = _puts(transport)
    assert _ranges(transport) == [
        "bytes 0-3932159/10000000",
        "bytes 3932160-7864319/10000000",
        "bytes 7864320-9999999/10000000",
    ]
    assert [p.content for p in puts] == [
        content[:3_932_160], content[3_932_160:7_864_320], content[7_864_320:]
    ]
    for put in puts:
        assert put.path == UPLOAD_URL  # verbatim, pre-authenticated
        assert put.auth is False
        assert put.mailbox == MAILBOX  # bytes count against the 150 MB / 5 min window
        assert put.params == {} and put.json is None
        assert put.headers["Content-Type"] == "application/octet-stream"
    assert b"".join(p.content for p in puts) == content
    assert att.attachment_id == "ATT/BIG"
    assert att.parent_item is msg


def test_10_mebibytes_and_exact_multiple_of_chunk(transport):
    msg = saved(transport)
    transport.session().accepted(CHUNK_SIZE).accepted(2 * CHUNK_SIZE).created("A")
    upload(msg, [FileAttachment("a.bin", data(10 * 1024 * 1024))])
    assert _ranges(transport) == [
        "bytes 0-3932159/10485760",
        "bytes 3932160-7864319/10485760",
        "bytes 7864320-10485759/10485760",
    ]
    transport.requests.clear()
    transport.session().accepted(CHUNK_SIZE).created("B")
    upload(msg, [FileAttachment("b.bin", data(2 * CHUNK_SIZE))])
    assert _ranges(transport) == ["bytes 0-3932159/7864320", "bytes 3932160-7864319/7864320"]


def test_inline_large_attachment_session_carries_content_id(transport):
    msg = saved(transport)
    transport.session().created("IMG")
    upload(msg, [FileAttachment("hero.jpg", data(3_100_000), is_inline=True, content_id="hero")])
    item = transport.requests[0].json["AttachmentItem"]
    assert item["isInline"] is True and item["contentId"] == "hero" and item["contentType"] == "image/jpeg"


def test_follows_next_expected_ranges_of_the_server(transport):
    msg = saved(transport)
    content = data(10_000_000)
    # OneDrive-style "start-" ranges; the server asks for part of chunk 2 again
    transport.session()
    transport.add({"nextExpectedRanges": ["3932160-"]})
    transport.add({"nextExpectedRanges": ["5000000-9999999"]})
    transport.add({"nextExpectedRanges": ["8932160-"]})
    transport.created("X")
    upload(msg, [FileAttachment("a.bin", content)])
    assert _ranges(transport) == [
        "bytes 0-3932159/10000000",
        "bytes 3932160-7864319/10000000",
        "bytes 5000000-8932159/10000000",
        "bytes 8932160-9999999/10000000",
    ]


@pytest.mark.parametrize(
    "header, expected",
    [
        ({"location": "https://outlook.office.com/api/v2.0/Users('u')/Messages('M')/Attachments('AA%3D%3D')"},
         "AA=="),
        # the id in EWS's form (ewsgraph._ids)
        ({"Location": "https://graph.microsoft.com/v1.0/users/u/messages/M/attachments/BB-_"}, "BB/+"),
    ],
)
def test_attachment_id_from_location(transport, header, expected):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(SESSION_THRESHOLD))
    transport.session().add(None, status=201, headers=header)
    upload(msg, [att])
    assert att.attachment_id == expected


def test_final_answer_without_location_is_unconfirmed(transport, caplog):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(SESSION_THRESHOLD))
    transport.session().add(None, status=201)
    with pytest.raises(UnconfirmedAttachmentError):
        upload(msg, [att])
    assert att.attachment_id is None and att._state == UNCONFIRMED
    assert "without an attachment id" in caplog.text
    assert "secret-token" not in caplog.text


def test_final_200_without_ranges_counts_as_done(transport):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(SESSION_THRESHOLD))
    transport.session().add({"id": "FROM-BODY"})
    upload(msg, [att])
    assert att.attachment_id == "FROM/BODY"


# --- failed chunks ------------------------------------------------------------------------------


def test_failed_chunk_resumes_from_session_status(transport):
    msg = saved(transport)
    content = data(10_000_000)
    transport.session().accepted(3_932_160)
    transport.add({"error": {"code": "InternalServerError"}}, status=500)
    transport.add({"nextExpectedRanges": ["3932160"]})  # GET uploadUrl
    transport.accepted(7_864_320).created("ATT1")
    att = FileAttachment("a.bin", content)
    upload(msg, [att])
    assert _calls(transport) == [
        ("POST", BASE + "/createUploadSession"),
        ("PUT", UPLOAD_URL),
        ("PUT", UPLOAD_URL),
        ("GET", UPLOAD_URL),
        ("PUT", UPLOAD_URL),
        ("PUT", UPLOAD_URL),
    ]
    assert transport.requests[3].auth is False
    assert _ranges(transport) == [
        "bytes 0-3932159/10000000",
        "bytes 3932160-7864319/10000000",
        "bytes 3932160-7864319/10000000",
        "bytes 7864320-9999999/10000000",
    ]
    assert att.attachment_id == "ATT1"


def test_416_resumes_where_the_server_already_is(transport):
    msg = saved(transport)
    transport.session().accepted(3_932_160).add(None, status=416)
    transport.add({"nextExpectedRanges": ["7864320-"]})
    transport.created("ATT1")
    upload(msg, [FileAttachment("a.bin", data(10_000_000))])
    assert _ranges(transport)[-1] == "bytes 7864320-9999999/10000000"


def test_network_error_resumes(transport):
    msg = saved(transport)
    transport.session().add_error(TransportError("connection reset"))
    transport.add({"nextExpectedRanges": ["0-"]})
    transport.created("ATT1")
    upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert _ranges(transport) == ["bytes 0-2999999/3000000"] * 2


def test_failed_status_query_cancels_and_raises_the_chunk_error(transport):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(10_000_000))
    transport.session().add(None, status=500).add(None, status=405)  # GET uploadUrl not allowed
    transport.add(None, status=204)  # DELETE uploadUrl
    with pytest.raises(ErrorInternalServerError):
        upload(msg, [att])
    assert _calls(transport)[-2:] == [("GET", UPLOAD_URL), ("DELETE", UPLOAD_URL)]
    assert transport.requests[-1].auth is False
    assert att.attachment_id is None and att._state == PENDING  # first chunk: nothing can exist


def test_status_without_ranges_cancels(transport):
    msg = saved(transport)
    transport.session().add(None, status=503).add({}).add(None, status=204)
    with pytest.raises(GraphHTTPError):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert _calls(transport)[-1] == ("DELETE", UPLOAD_URL)


def test_resumes_are_bounded(transport):
    msg = saved(transport)
    transport.session()
    for _ in range(3):
        transport.add(None, status=500).add({"nextExpectedRanges": ["0-"]})
    transport.add(None, status=500).add(None, status=204)
    with pytest.raises(ErrorInternalServerError):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert len(_puts(transport)) == 4
    assert _calls(transport)[-1] == ("DELETE", UPLOAD_URL)


def test_no_progress_is_bounded(transport):
    msg = saved(transport)
    transport.session()
    for _ in range(4):
        transport.add({"nextExpectedRanges": ["0-"]})
    transport.add(None, status=204)
    with pytest.raises(EwsGraphError, match="no progress"):
        upload(msg, [FileAttachment("a.bin", data(10_000_000))])
    assert _calls(transport)[-1] == ("DELETE", UPLOAD_URL)


def test_bad_request_cancels_without_resume(transport):
    msg = saved(transport)
    transport.session().add({"error": {"code": "InvalidRange"}}, status=400).add(None, status=204)
    with pytest.raises(ErrorInvalidRequest):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert [m for m, _ in _calls(transport)] == ["POST", "PUT", "DELETE"]


def test_rate_limit_cancels_and_raises(transport):
    msg = saved(transport)
    transport.session().add_error(RateLimitError("gave up", wait=30)).add_error(RateLimitError("still"))
    with pytest.raises(RateLimitError, match="gave up"):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert _calls(transport)[-1] == ("DELETE", UPLOAD_URL)  # cancel failure is swallowed


@pytest.mark.parametrize("status", [401, 403, 404, 410])
def test_expired_session_restarts_from_byte_zero(transport, status):
    msg = saved(transport)
    content = data(10_000_000)
    transport.session().accepted(3_932_160).add(None, status=status)
    transport.session(UPLOAD_URL_2).accepted(3_932_160).accepted(7_864_320).created("ATT1")
    att = FileAttachment("a.bin", content)
    upload(msg, [att])
    assert [(m, p) for m, p in _calls(transport) if m != "PUT"] == [
        ("POST", BASE + "/createUploadSession"),
        ("POST", BASE + "/createUploadSession"),
    ]
    assert [p.path for p in _puts(transport)] == [UPLOAD_URL] * 2 + [UPLOAD_URL_2] * 3
    assert _ranges(transport)[2:] == [
        "bytes 0-3932159/10000000",
        "bytes 3932160-7864319/10000000",
        "bytes 7864320-9999999/10000000",
    ]
    assert att.attachment_id == "ATT1"


def test_second_expiry_raises(transport):
    msg = saved(transport)
    transport.session().accepted(3_932_160).add(None, status=404)
    transport.session(UPLOAD_URL_2).accepted(3_932_160).add(None, status=404)
    with pytest.raises(ErrorItemNotFound):
        upload(msg, [FileAttachment("a.bin", data(10_000_000))])


def test_session_gone_on_last_chunk_is_not_restarted(transport):
    msg = saved(transport)
    transport.session().accepted(3_932_160).accepted(7_864_320).add(None, status=404)
    att = FileAttachment("a.bin", data(10_000_000))
    with pytest.raises(ErrorItemNotFound):
        upload(msg, [att])
    assert [m for m, _ in _calls(transport)] == ["POST", "PUT", "PUT", "PUT"]  # no new session, no cancel
    assert att._state == UNCONFIRMED


def test_create_session_errors(transport):
    msg = saved(transport)
    transport.add({"error": {"code": "ErrorAccessDenied"}}, status=403)
    with pytest.raises(MissingPermission) as info:
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    assert info.value.required == ("Mail.ReadWrite",) and info.value.status == 403

    transport.add({"uploadUrl": "http://insecure.example/upload"}, status=201)
    with pytest.raises(EwsGraphError, match="https uploadUrl"):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    transport.add({}, status=201)
    with pytest.raises(EwsGraphError, match="uploadUrl"):
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])


def test_post_403_is_missing_permission(transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission, match="Access is denied") as info:
        upload(saved(transport), [FileAttachment("a.txt", b"x")])
    assert info.value.required == ("Mail.ReadWrite",) and "RBAC" in info.value.hint


# --- preconditions and partial failure ----------------------------------------------------------


def test_preconditions_fail_before_any_request(transport):
    with pytest.raises(ValueError, match="no id"):
        upload(unsaved(transport), [FileAttachment("a.txt", b"x")])
    from ewsgraph.items import Message

    with pytest.raises(ValueError, match="account"):
        upload(Message(id="MSG1"), [FileAttachment("a.txt", b"x")])
    msg = saved(transport)
    with pytest.raises(ValueError, match="already been created"):
        upload(msg, [FileAttachment("a.txt", b"x", attachment_id="OLD")])
    with pytest.raises(ValueError, match="another item"):
        upload(msg, [FileAttachment("a.txt", b"x", parent_item=saved(transport, "OTHER"))])
    with pytest.raises(TypeError):
        upload(msg, [FileAttachment("a.txt", b"x"), ItemAttachment(name="fwd", item=object())])
    with pytest.raises(ValueError, match="name"):
        upload(msg, [FileAttachment("a.txt", b"x"), FileAttachment(content=b"y")])
    with pytest.raises(TypeError):
        upload(msg, FileAttachment("a.txt", b"x"))
    assert transport.requests == []


def test_partial_failure_keeps_every_attachment_with_its_state(transport):
    msg = saved(transport)
    first, second, third = (FileAttachment(f"{n}.txt", b"x") for n in "abc")
    transport.add({"id": "A1"}, status=201).add(None, status=500)
    with pytest.raises(ErrorInternalServerError):
        upload(msg, [first, second, third])
    assert len(transport.requests) == 2  # stopped at the first failure
    assert (first.attachment_id, first._state) == ("A1", ATTACHED)
    assert (second.attachment_id, second._state) == (None, UNCONFIRMED)  # 5xx on the POST
    assert third._state == PENDING  # never attempted
    assert msg._attachment_state().items == [first, second, third]
    assert all(att.parent_item is msg for att in (first, second, third))


def test_item_id_is_quoted_in_paths(transport):
    msg = saved(transport, "AAMk/x+y=")
    transport.add({"id": "A"}, status=201)
    upload(msg, [FileAttachment("a.txt", b"x")])
    assert transport.requests[0].path == f"/users/{MAILBOX}/messages/AAMk-x_y%3D/attachments"


def test_session_errors_from_any_transport_are_redacted(transport):
    """A transport (or Graph) may put the session URL into an error and its cause: queries are removed."""
    msg = saved(transport)
    cause = OSError(f"connect to {UPLOAD_URL} refused")
    error = TransportError(f"PUT {UPLOAD_URL} failed")
    error.__cause__ = cause
    transport.session().add_error(error)
    transport.add({"error": {"code": "Gone", "message": f"{UPLOAD_URL} is gone"}}, status=404)  # GET
    transport.add(None, status=204)  # DELETE
    with pytest.raises(TransportError) as info:
        upload(msg, [FileAttachment("a.bin", data(SESSION_THRESHOLD))])
    rendered = str(info.value) + "".join(traceback.format_exception(type(info.value), info.value,
                                                                   info.value.__traceback__))
    assert "AttachmentSessions('S1')?<redacted>" in rendered
    assert "authtoken=" not in rendered and "secret-token" not in rendered
