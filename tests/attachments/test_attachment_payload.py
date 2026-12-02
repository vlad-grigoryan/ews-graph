"""Inline payload (sendMail / POST messages), INLINE_LIMIT and validation. No requests at all."""

import base64

import pytest

from ewsgraph.attachments import (
    CHUNK_SIZE,
    INLINE_LIMIT,
    SESSION_THRESHOLD,
    FileAttachment,
    ItemAttachment,
    inline_payload,
    needs_upload,
)
from ewsgraph.attachments import _upload as upload_module


def test_inline_payload_is_graph_file_attachment_with_base64():
    att = FileAttachment("report.txt", b"hello \x00\xff world")
    assert inline_payload([att]) == [
        {
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": "report.txt",
            "contentType": "text/plain",
            "contentBytes": base64.b64encode(b"hello \x00\xff world").decode(),
            "isInline": False,
        }
    ]
    assert att.content_type == "text/plain"  # exchangelib's clean() stores the guess


def test_inline_image_carries_is_inline_and_content_id():
    png = b"\x89PNG\r\n\x1a\n" + bytes(100)
    att = FileAttachment(name="logo.png", content=png, is_inline=True, content_id="logo@cid")
    (payload,) = inline_payload([att])
    assert payload["isInline"] is True
    assert payload["contentId"] == "logo@cid"
    assert payload["contentType"] == "image/png"
    assert base64.b64decode(payload["contentBytes"]) == png


def test_content_type_explicit_kept_and_unknown_extension_defaults():
    explicit = FileAttachment("data.bin", b"x", content_type="application/x-custom")
    unknown = FileAttachment("noext", b"x")
    first, second = inline_payload([explicit, unknown])
    assert first["contentType"] == "application/x-custom"
    assert second["contentType"] == "application/octet-stream"


def test_empty_file_is_valid():
    (payload,) = inline_payload([FileAttachment("empty.txt", b"")])
    assert payload["contentBytes"] == ""
    assert needs_upload([FileAttachment("empty.txt", b"")]) is False


def test_bytes_like_content_is_copied_to_bytes():
    att = FileAttachment("a.bin", bytearray(b"abc"))
    assert att.content == b"abc" and isinstance(att.content, bytes)
    assert FileAttachment("b.bin", memoryview(b"xyz")).content == b"xyz"


def test_inline_limit_boundary():
    assert needs_upload([FileAttachment("a", bytes(INLINE_LIMIT))]) is False
    assert len(inline_payload([FileAttachment("a", bytes(INLINE_LIMIT))])) == 1
    assert needs_upload([FileAttachment("a", bytes(INLINE_LIMIT + 1))]) is True
    with pytest.raises(ValueError, match="INLINE_LIMIT"):
        inline_payload([FileAttachment("a", bytes(INLINE_LIMIT + 1))])


def test_inline_limit_counts_the_total_of_all_attachments():
    half = INLINE_LIMIT // 2
    pair = [FileAttachment("a", bytes(half)), FileAttachment("b", bytes(INLINE_LIMIT - half))]
    assert needs_upload(pair) is False
    assert needs_upload([*pair, FileAttachment("c", b"x")]) is True


def test_plan_sizes_1kb_inline_2_9mb_and_10mb_need_upload():
    assert needs_upload([FileAttachment("1k", bytes(1024))]) is False
    assert needs_upload([FileAttachment("2.9m", bytes(2_900_000))]) is True
    assert needs_upload([FileAttachment("10m", bytes(10_000_000))]) is True


def test_no_attachments():
    assert needs_upload([]) is False
    assert inline_payload([]) == []
    assert needs_upload(iter([])) is False


def test_sizes_are_justified_by_the_graph_limits():
    four_mb_strict = 4_000_000
    encoded = len(base64.b64encode(bytes(INLINE_LIMIT)))
    assert encoded + 600_000 < four_mb_strict  # room for the message body and metadata
    assert len(base64.b64encode(bytes(SESSION_THRESHOLD - 1))) + 1_000 < 4 * 1024 * 1024
    assert CHUNK_SIZE % (320 * 1024) == 0
    assert CHUNK_SIZE < four_mb_strict < CHUNK_SIZE + 320 * 1024
    assert INLINE_LIMIT < SESSION_THRESHOLD


@pytest.mark.parametrize("func", [needs_upload, inline_payload])
def test_item_attachment_needs_an_item(func):
    with pytest.raises(TypeError, match="must be of type Item"):
        func([ItemAttachment(name="fwd", item=object())])
    with pytest.raises(ValueError, match="has no item"):
        func([ItemAttachment(name="fwd")])


@pytest.mark.parametrize("func", [needs_upload, inline_payload])
def test_invalid_attachments_raise(func):
    with pytest.raises(TypeError):
        func(["not an attachment"])
    with pytest.raises(TypeError, match="list"):
        func(FileAttachment("a", b"x"))
    with pytest.raises(ValueError, match="name"):
        func([FileAttachment(content=b"x")])
    with pytest.raises(ValueError, match="no content"):
        func([FileAttachment("a")])


def test_too_large_is_refused_before_any_request(monkeypatch):
    monkeypatch.setattr(upload_module, "MAX_ATTACHMENT_SIZE", 10)
    with pytest.raises(ValueError, match="150 MB"):
        needs_upload([FileAttachment("big", bytes(11))])


def test_content_must_be_bytes():
    with pytest.raises(TypeError):
        FileAttachment("a.txt", "text, not bytes")
    att = FileAttachment("a.txt", b"x")
    with pytest.raises(TypeError):
        att.content = "text"
    att.content = b"new"
    assert att.content == b"new"
