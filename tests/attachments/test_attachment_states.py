"""Attachment states across failures (OWNERSHIP.md "Wave 2 fix pass"): attached / pending / unconfirmed.

Classification of one upload, the mixin methods send() calls, the warnings of attach()/detach(), and
the end-to-end retry of send() with a 10 MB attachment (D2's real send()).
"""

import warnings

import pytest
from att_support import BASE, UPLOAD_URL, UPLOAD_URL_2, data, file_json, saved, unsaved

from ewsgraph.attachments import CHUNK_SIZE, SESSION_THRESHOLD, FileAttachment, upload
from ewsgraph.attachments._models import ATTACHED, PENDING, UNCONFIRMED
from ewsgraph.errors import (
    ErrorInternalServerError,
    ErrorInvalidRequest,
    ErrorItemNotFound,
    ErrorServerBusy,
    GraphHTTPError,
    MissingPermission,
    RateLimitError,
    TransportError,
    UnconfirmedAttachmentError,
    mark_outcome_unknown,
)

TWO_CHUNKS = CHUNK_SIZE + 1000  # first chunk is not the final one
SEND = f"{BASE.rsplit('/attachments', 1)[0]}/send"


def _calls(transport):
    return [(r.method, r.path) for r in transport.requests]


def _unconfirmed(transport, att):
    """Make `att` unconfirmed on a saved item: a single POST that times out."""
    msg = saved(transport)
    transport.add_error(TransportError("read timed out"))
    with pytest.raises(TransportError):
        msg.attach(att)
    assert att._state == UNCONFIRMED
    transport.requests.clear()
    return msg


# --- classification: single POST ----------------------------------------------------------------


@pytest.mark.parametrize("status", [400, 403, 404, 413, 429])
def test_post_4xx_is_pending(transport, status):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add({"error": {"code": "X"}}, status=status)
    with pytest.raises(GraphHTTPError) as info:
        upload(msg, [att])
    assert status != 403 or info.type is MissingPermission
    assert att._state == PENDING and att.attachment_id is None
    assert msg._attachments_to_send() == [att]  # retried automatically by the next send()


def _http(cls, status):
    return cls(f"Graph returned HTTP {status}", status=status)


@pytest.mark.parametrize(
    "failure",
    [
        # The transport retries a POST only after 429, 401 or a request that never left (Transport
        # rule), so giving up on it proves Graph never processed it.
        pytest.param(
            RateLimitError("gave up", wait=60, last_error=_http(ErrorServerBusy, 429)), id="after-429"
        ),
        pytest.param(RateLimitError("mailbox is backing off", wait=60), id="no-attempt"),
    ],
)
def test_post_rate_limit_is_pending(transport, failure):
    """Fix pass 2 re-check: a RateLimitError was unconfirmed only because POST used to be retried on 503."""
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add_error(failure)
    with pytest.raises(RateLimitError):
        upload(msg, [att])
    assert att._state == PENDING and not att._ambiguous
    assert msg._attachments_to_send() == [att]


@pytest.mark.parametrize(
    "failure",
    [
        pytest.param(dict(status=408), id="408"),
        pytest.param(dict(status=500), id="500"),
        pytest.param(dict(status=503), id="503"),
        pytest.param(dict(status=504), id="504"),
        pytest.param(TransportError("read timed out"), id="timeout"),
        pytest.param(TransportError("connection reset by peer"), id="connection-loss"),
        # P5: the transport's verdict wins over the status.
        pytest.param(mark_outcome_unknown(_http(ErrorInvalidRequest, 400)), id="400-outcome-unknown"),
        pytest.param(mark_outcome_unknown(_http(ErrorItemNotFound, 404)), id="404-outcome-unknown"),
        pytest.param(mark_outcome_unknown(RateLimitError("gave up")), id="rate-limit-outcome-unknown"),
        pytest.param(
            RateLimitError("gave up", last_error=mark_outcome_unknown(_http(ErrorServerBusy, 503))),
            id="rate-limit-after-unknown",
        ),
        # A transport that (against the rule) retried a POST after 503 and then gave up.
        pytest.param(
            RateLimitError("gave up", last_error=_http(ErrorServerBusy, 503)), id="rate-limit-after-503"
        ),
        pytest.param(
            RateLimitError("gave up", last_error=TransportError("reset")), id="rate-limit-after-network"
        ),
    ],
)
def test_post_without_definite_answer_is_unconfirmed(transport, failure):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    if isinstance(failure, BaseException):
        transport.add_error(failure)
    else:
        transport.add(None, **failure)
    with pytest.raises(Exception) as info:
        upload(msg, [att])
    assert info.type is not UnconfirmedAttachmentError  # the original failure is re-raised
    assert att._state == UNCONFIRMED and att.attachment_id is None
    with pytest.raises(UnconfirmedAttachmentError) as refused:
        msg._attachments_to_send()
    assert refused.value.attachments == ("a.txt",) and refused.value.item_id == "MSG1"


def test_post_2xx_without_id_raises_and_is_unconfirmed(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add({"size": 10}, status=201)
    with pytest.raises(UnconfirmedAttachmentError, match="a.txt"):
        msg.attach(att)
    assert att._state == UNCONFIRMED and msg._attachment_state().items == [att]


# --- classification: upload session ------------------------------------------------------------


@pytest.mark.parametrize("status", [400, 408, 413])
def test_non_final_chunk_4xx_then_cancel_is_pending(transport, status):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(TWO_CHUNKS))
    transport.session().add({"error": {"code": "X"}}, status=status).add(None, status=204)
    with pytest.raises(GraphHTTPError):
        upload(msg, [att])
    assert _calls(transport)[-1] == ("DELETE", UPLOAD_URL)
    assert att._state == PENDING


def test_create_session_failure_is_pending(transport):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(SESSION_THRESHOLD))
    transport.add_error(TransportError("read timed out"))  # POST createUploadSession
    with pytest.raises(TransportError):
        upload(msg, [att])
    assert att._state == PENDING  # no byte of the final chunk ever left


def test_non_final_chunk_network_errors_then_cancel_is_pending(transport):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(TWO_CHUNKS))
    transport.session().add_error(TransportError("reset")).add_error(TransportError("status query failed"))
    transport.add(None, status=204)
    with pytest.raises(TransportError, match="reset"):
        upload(msg, [att])
    assert att._state == PENDING


@pytest.mark.parametrize(
    "failure",
    [
        pytest.param(dict(status=404), id="404"),  # the transport may have retried a PUT that completed
        pytest.param(dict(status=410), id="410"),
        pytest.param(dict(status=400), id="400"),
        pytest.param(dict(status=408), id="408"),
        pytest.param(dict(status=500), id="500"),
        pytest.param(TransportError("read timed out"), id="timeout"),
        pytest.param(RateLimitError("gave up"), id="rate-limit"),
    ],
)
def test_final_chunk_failure_is_unconfirmed(transport, failure):
    msg = saved(transport)
    att = FileAttachment("a.bin", data(TWO_CHUNKS))
    transport.session().accepted(CHUNK_SIZE)
    if isinstance(failure, BaseException):
        transport.add_error(failure)
    else:
        transport.add({"error": {"code": "X"}}, **failure)
    # Whatever the client then tries (status query, cancel) answers 404: the session is gone.
    transport.add(None, status=404).add(None, status=404)
    with pytest.raises(Exception) as info:
        upload(msg, [att])
    transport._queue.clear()  # the 404s a given failure did not need
    assert info.type is not UnconfirmedAttachmentError
    assert att._state == UNCONFIRMED
    assert [m for m, p in _calls(transport) if p.endswith("/createUploadSession")] == ["POST"]  # no restart


def test_final_chunk_resumed_in_the_same_session_can_still_attach(transport):
    """One session creates at most one attachment: resuming it after a failed final PUT is safe."""
    msg = saved(transport)
    att = FileAttachment("a.bin", data(SESSION_THRESHOLD))
    transport.session().add(None, status=500).add({"nextExpectedRanges": ["0-"]}).created("ATT1")
    upload(msg, [att])
    assert (att._state, att.attachment_id) == (ATTACHED, "ATT1")
    assert att._ambiguous is False


def test_ambiguity_sticks_within_one_upload(transport):
    """After a failed final chunk, a 400 on an earlier range (resume) is still unconfirmed."""
    msg = saved(transport)
    att = FileAttachment("a.bin", data(TWO_CHUNKS))
    transport.session().accepted(CHUNK_SIZE).add(None, status=500)
    transport.add({"nextExpectedRanges": ["0-"]})  # GET uploadUrl
    transport.add({"error": {"code": "InvalidRange"}}, status=400).add(None, status=204)
    with pytest.raises(ErrorInvalidRequest):
        upload(msg, [att])
    assert att._state == UNCONFIRMED


def test_no_new_session_once_the_final_chunk_was_sent(transport):
    """Session gone on a resumed earlier range after a failed final chunk: no restart (no duplicate)."""
    msg = saved(transport)
    att = FileAttachment("a.bin", data(TWO_CHUNKS))
    transport.session().accepted(CHUNK_SIZE).add(None, status=500)
    transport.add({"nextExpectedRanges": ["0-"]})
    transport.add(None, status=404)  # PUT bytes 0-..., not the final range
    with pytest.raises(ErrorItemNotFound):
        upload(msg, [att])
    assert sum(1 for _, p in _calls(transport) if p.endswith("/createUploadSession")) == 1
    assert att._state == UNCONFIRMED


def test_ambiguity_sticks_across_attach_again(transport):
    att = FileAttachment("a.txt", b"x")
    msg = _unconfirmed(transport, att)
    transport.add({"error": {"code": "ErrorQuotaExceeded"}}, status=400)
    with pytest.warns(UserWarning, match="duplicate"):
        with pytest.raises(ErrorInvalidRequest):
            msg.attach(att)
    assert att._state == UNCONFIRMED  # the first attempt may still have created it
    with pytest.raises(UnconfirmedAttachmentError):
        msg._attachments_to_send()


@pytest.mark.parametrize(
    "failure",
    [
        pytest.param(dict(status=400), id="refused"),
        pytest.param(TransportError("read timed out"), id="timeout"),
    ],
)
def test_attach_again_unattempted_unconfirmed_stays_unconfirmed(transport, failure):
    """P4: attach(a, b), both unconfirmed, a's retry fails: b was never retried, so it stays unconfirmed."""
    msg = saved(transport)
    a, b = FileAttachment("a.txt", b"x"), FileAttachment("b.txt", b"y")
    for att in (a, b):
        transport.add_error(TransportError("read timed out"))
        with pytest.raises(TransportError):
            msg.attach(att)
    transport.requests.clear()

    if isinstance(failure, BaseException):
        transport.add_error(failure)
    else:
        transport.add({"error": {"code": "X"}}, **failure)
    with pytest.warns(UserWarning, match="duplicate") as caught:
        with pytest.raises((ErrorInvalidRequest, TransportError)):
            msg.attach(a, b)
    assert sorted(str(w.message).split("'")[1] for w in caught) == ["a.txt", "b.txt"]  # warned up front
    assert _calls(transport) == [("POST", BASE)]  # only a's retry
    assert (a._state, b._state) == (UNCONFIRMED, UNCONFIRMED)
    assert b._ambiguous and b.parent_item is msg and msg._attachment_state().items == [a, b]
    with pytest.raises(UnconfirmedAttachmentError) as info:
        msg._attachments_to_send()
    assert info.value.attachments == ("a.txt", "b.txt")

    # Dropping a does not make b sendable, and the automatic upload leaves it alone.
    with pytest.warns(UserWarning, match="may still exist"):
        msg.detach(a)
    with pytest.raises(UnconfirmedAttachmentError) as info:
        msg._attachments_to_send()
    assert info.value.attachments == ("b.txt",)
    msg._upload_pending_attachments()
    assert _calls(transport) == [("POST", BASE)] and b._state == UNCONFIRMED


# --- warnings: attach() / detach() of an unconfirmed attachment ---------------------------------


def test_attach_again_warns_and_uploads(transport):
    att = FileAttachment("a.txt", b"x")
    msg = _unconfirmed(transport, att)
    transport.add({"id": "ATT2"}, status=201)
    with pytest.warns(UserWarning, match="may create a duplicate"):
        msg.attach(att)
    assert _calls(transport) == [("POST", BASE)]
    assert (att._state, att.attachment_id, att._ambiguous) == (ATTACHED, "ATT2", False)
    assert msg._attachments_to_send() == []
    assert msg._attachment_state().items == [att]


def test_detach_drops_locally_and_warns(transport):
    att = FileAttachment("a.txt", b"x")
    msg = _unconfirmed(transport, att)
    with pytest.warns(UserWarning, match="may still exist on the server"):
        msg.detach(att)
    assert transport.requests == []  # no DELETE: there is no id to delete
    assert att.parent_item is None and att._state == PENDING and att._ambiguous is False
    assert msg._attachments_to_send() == []
    # The next read lists what the server has (the first upload did complete, as it turns out).
    transport.add({"value": [file_json("ATT1", "a.txt")]})
    assert [a.attachment_id for a in msg.attachments] == ["ATT1"]


def test_no_warning_for_pending_or_attached(transport):
    msg = saved(transport)
    a, b = FileAttachment("a.txt", b"x"), FileAttachment("b.txt", b"y")
    transport.add({"error": {"code": "X"}}, status=400)
    with pytest.raises(ErrorInvalidRequest):
        msg.attach(a)
    transport.add({"id": "A"}, status=201).add({"id": "B"}, status=201).add(None, status=204)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        msg.attach(a)  # pending: retried without a warning
        msg.attach(b)
        msg.attach(b)  # attached: nothing to do
        msg.detach(a)
    assert _calls(transport)[-1] == ("DELETE", BASE + "/A")


def test_unconfirmed_is_not_matched_to_a_graph_entry(transport):
    """Never resolved automatically: a listed attachment with the same name stays a separate entry."""
    att = FileAttachment("a.txt", b"x")
    msg = _unconfirmed(transport, att)
    transport.add({"value": [file_json("X", "a.txt")]})
    listed = msg.attachments
    assert len(listed) == 2 and listed[1] is att and att._state == UNCONFIRMED


# --- a failed attach() on a saved item, and partial batches -------------------------------------


def test_failed_attach_keeps_the_attachment_with_its_state(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add({"error": {"code": "X"}}, status=400)
    with pytest.raises(ErrorInvalidRequest):
        msg.attach(att)
    assert msg._attachment_state().items == [att] and att.parent_item is msg and att._state == PENDING


def test_partial_batch_definite_failure(transport):
    msg = saved(transport)
    a, b, c = (FileAttachment(f"{n}.txt", b"x") for n in "abc")
    transport.add({"id": "A"}, status=201).add({"error": {"code": "X"}}, status=400)
    with pytest.raises(ErrorInvalidRequest):
        msg.attach(a, b, c)
    assert [x._state for x in (a, b, c)] == [ATTACHED, PENDING, PENDING]
    assert msg._attachment_state().items == [a, b, c]
    assert msg._attachments_to_send() == [b, c]
    transport.add({"id": "B"}, status=201).add({"id": "C"}, status=201)
    msg._upload_pending_attachments()
    assert [x.attachment_id for x in (a, b, c)] == ["A", "B", "C"]
    assert [m for m, _ in _calls(transport)] == ["POST"] * 4  # a once, b twice, c once


def test_partial_batch_ambiguous_failure(transport):
    msg = saved(transport)
    a, b, c = (FileAttachment(f"{n}.txt", b"x") for n in "abc")
    transport.add({"id": "A"}, status=201).add_error(TransportError("read timed out"))
    with pytest.raises(TransportError):
        msg.attach(a, b, c)
    assert [x._state for x in (a, b, c)] == [ATTACHED, UNCONFIRMED, PENDING]
    with pytest.raises(UnconfirmedAttachmentError) as info:
        msg._attachments_to_send()
    assert info.value.attachments == ("b.txt",)


def test_failed_validation_changes_nothing(transport):
    msg = saved(transport)
    good = FileAttachment("a.txt", b"x")
    with pytest.raises(ValueError, match="name"):
        msg.attach(good, FileAttachment(content=b"y"))
    assert transport.requests == [] and good.parent_item is None
    assert msg._attachment_state().items == []


# --- mixin methods for send() -------------------------------------------------------------------


def test_attachments_to_send_is_non_destructive(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x")
    transport.add({"value": []})
    msg.attachments.append(att)  # queued, not uploaded (exchangelib list semantics)
    transport.requests.clear()
    assert msg._attachments_to_send() == [att]
    assert msg._attachments_to_send() == [att]
    assert transport.requests == []


def test_upload_pending_requires_an_id(transport):
    msg = unsaved(transport)
    msg.attach(FileAttachment("a.txt", b"x"))
    with pytest.raises(ValueError, match="no id"):
        msg._upload_pending_attachments()


def test_upload_pending_validates_all_then_uploads_in_order(transport):
    msg = unsaved(transport)
    small, large = FileAttachment("s.txt", b"x"), FileAttachment("l.bin", data(SESSION_THRESHOLD))
    msg.attach(small, large)
    msg._attachments_to_send()
    msg.id = "MSG1"
    transport.add({"id": "S"}, status=201).session().created("L")
    msg._upload_pending_attachments()
    assert [m for m, _ in _calls(transport)] == ["POST", "POST", "PUT"]
    assert [(x._state, x.attachment_id) for x in (small, large)] == [(ATTACHED, "S"), (ATTACHED, "L")]
    msg._upload_pending_attachments()  # nothing left
    assert len(transport.requests) == 3


def test_upload_pending_skips_unconfirmed(transport):
    stuck = FileAttachment("stuck.txt", b"x")
    msg = _unconfirmed(transport, stuck)
    later = FileAttachment("later.txt", b"y")
    transport.add({"value": []})
    msg.attachments.append(later)
    transport.add({"id": "L"}, status=201)
    msg._upload_pending_attachments()
    assert _calls(transport) == [("GET", BASE), ("POST", BASE)] and later._state == ATTACHED
    assert stuck._state == UNCONFIRMED


def test_mark_sent_inline(transport):
    msg = unsaved(transport)
    att = FileAttachment("a.txt", b"x")
    msg.attach(att)
    to_send = msg._attachments_to_send()
    msg.id = "MSG1"  # POST messages answered 201 with the new draft
    msg._mark_attachments_sent_inline(to_send)
    assert att._state == ATTACHED and att.attachment_id is None
    assert msg._attachments_to_send() == []


def test_deleted_draft_makes_unconfirmed_ones_pending_for_a_new_message(transport):
    att = FileAttachment("a.txt", b"x")
    msg = _unconfirmed(transport, att)
    msg.id = None  # e.g. delete(): the draft that may hold it is gone
    assert msg._attachments_to_send() == [att] and att._state == PENDING and not att._ambiguous


# --- end to end with send() (stream D2's current send paths) ------------------------------------


def _draft(transport):
    from ewsgraph.items import Message
    from ewsgraph.testing.fixtures import make_account

    return Message(account=make_account(transport), subject="report")


def test_send_retry_after_definite_failure_uploads_the_10mb_attachment(transport):
    """The retry that used to send the draft without its 10 MB attachment."""
    msg = _draft(transport)
    att = FileAttachment("video.bin", data(10_000_000))
    msg.attach(att)
    transport.add({"id": "MSG1", "changeKey": "ck"}, status=201)  # POST mailFolders/drafts/messages
    transport.session().add({"error": {"code": "InvalidRange"}}, status=400).add(None, status=204)
    with pytest.raises(ErrorInvalidRequest):
        msg.send()
    assert msg.id == "MSG1"  # the draft is kept
    assert att._state == PENDING
    assert ("POST", SEND) not in _calls(transport)

    transport.requests.clear()
    transport.session(UPLOAD_URL_2).accepted(3_932_160).accepted(7_864_320).created("ATT1")
    transport.add(None, status=202)  # POST .../send
    msg.send()
    assert _calls(transport) == [
        ("POST", BASE + "/createUploadSession"),
        ("PUT", UPLOAD_URL_2),
        ("PUT", UPLOAD_URL_2),
        ("PUT", UPLOAD_URL_2),
        ("POST", SEND),
    ]
    assert att.attachment_id == "ATT1"


def test_send_retry_refuses_an_unconfirmed_10mb_attachment(transport):
    msg = _draft(transport)
    att = FileAttachment("video.bin", data(10_000_000))
    msg.attach(att)
    transport.add({"id": "MSG1"}, status=201)
    transport.session().accepted(3_932_160).accepted(7_864_320)
    transport.add_error(TransportError("read timed out"))  # final chunk
    transport.add(None, status=404).add(None, status=404)  # status query and cancel: session gone
    with pytest.raises(TransportError):
        msg.send()
    assert att._state == UNCONFIRMED

    transport.requests.clear()
    with pytest.raises(UnconfirmedAttachmentError) as info:
        msg.send()
    assert info.value.attachments == ("video.bin",) and info.value.item_id == "MSG1"
    assert transport.requests == []  # neither uploaded again nor sent

    # The caller decides: attach() again (warned) and send.
    transport.session(UPLOAD_URL_2).accepted(3_932_160).accepted(7_864_320).created("ATT2")
    with pytest.warns(UserWarning, match="duplicate"):
        msg.attach(att)
    transport.add(None, status=202)
    msg.send()
    assert _calls(transport)[-1] == ("POST", SEND)
    assert att.attachment_id == "ATT2"


def test_save_then_send_completes_a_draft_after_a_failed_upload(transport):
    msg = _draft(transport)
    att = FileAttachment("video.bin", data(10_000_000))
    msg.attach(att)
    transport.add({"id": "MSG1"}, status=201)
    transport.add({"error": {"code": "ErrorInternalServerError"}}, status=500)  # createUploadSession
    with pytest.raises(ErrorInternalServerError):
        msg.save()
    assert msg.id == "MSG1" and att._state == PENDING

    transport.requests.clear()
    transport.session().accepted(3_932_160).accepted(7_864_320).created("ATT1").add(None, status=202)
    msg.send()
    assert [m for m, _ in _calls(transport)] == ["POST", "PUT", "PUT", "PUT", "POST"]
    assert _calls(transport)[-1] == ("POST", SEND)
