"""Sending attachment bytes to Graph: inline JSON, POST .../attachments, or an upload session.

Size rules (PLAN.md "Что покрывает v1": POST /attachments up to 3 MB, larger via createUploadSession):

* INLINE_LIMIT = 2 500 000 raw bytes, the total that may ride inside one sendMail or POST /messages.
  Graph caps a JSON request at 4 MB and base64 inflates by 4/3: 2.5 MB of files become 3 333 336
  bytes of contentBytes, which leaves at least 666 664 bytes (one sixth of the request, even with
  the strict decimal reading 4 000 000) for the message body, recipients and attachment metadata.
  Above it, send() saves a draft, uploads, and sends: two more requests, no request-size risk.
* SESSION_THRESHOLD = 3 000 000: Microsoft's rule is "under 3 MB: one POST .../attachments; 3 MB to
  150 MB: upload session". base64 of 2 999 999 bytes is 4 000 000 characters, which with the JSON
  around it fits under 4 MiB, the reading of "4 MB" this threshold relies on (tenant check).
* CHUNK_SIZE = 12 x 320 KiB = 3 932 160 bytes per PUT. Every chunk but the last must be a multiple
  of 320 KiB, and Outlook takes less than 4 MB per PUT; 12 x 320 KiB is the largest multiple below
  both readings of 4 MB (13 x 320 KiB = 4 259 840 is over both). Largest means fewest requests
  against the 10 000 per 10 min and 4-concurrent mailbox limits: 3 PUTs for 10 MB, 40 for 150 MiB.
  Each PUT is booked by the transport against the 150 MB / 5 min upload window as it goes.
* MAX_ATTACHMENT_SIZE = 150 MiB: anything larger is refused before a request; between 150 000 000
  and 150 MiB Graph decides.
* ITEM_JSON_LIMIT = 4 000 000 bytes of JSON for an item attachment: it is always created by one
  request (inline, or one POST .../attachments), since upload sessions take files only. Its JSON
  counts 3/4 against INLINE_LIMIT, as base64 file bytes do.

Upload session (POST .../createUploadSession, then PUT chunks to uploadUrl with Content-Range and
auth=False because the URL is pre-authenticated and rejects a bearer token). Retrying one PUT
(429, 503, network) is the transport's job. When a PUT still fails:

* 416, 5xx or a network error: ask the session where it stands (GET uploadUrl) and resume from its
  nextExpectedRanges, at most MAX_RESUMES times per attachment. Resuming the same session is safe
  even after a failed final chunk: one session creates at most one attachment.
* 401, 403, 404 or 410 before the final chunk was ever sent: the session expired or was dropped. A
  new session is created and the file sent again from byte 0, at most MAX_RESTARTS times.
* the same once the final chunk has been sent: raised as is. The session may have completed and
  only the answer was lost (or the transport retried the PUT and the retry found the session
  gone); starting over could attach the file twice.
* anything else (400, RateLimitError, a failed status query, no resume left): the session is
  cancelled (DELETE uploadUrl, best effort) and the error raised.
The final PUT answers 201 with a Location header ending in Attachments('<id>'): that is the id.

Outcome of one upload, recorded on the attachment (OWNERSHIP.md "Wave 2 fix pass" and "fix pass 2"):

* ATTACHED: Graph returned the attachment id.
* PENDING (definite failure): on the single POST, a 4xx other than 408 whose error does not carry
  `outcome_unknown`, or a RateLimitError whose last error is such a 4xx (or absent): under the
  Transport rule a POST is retried only after 429, a 401 or a request that never left, so a
  transport that gave up retrying it proves Graph never processed it. In an upload session, any
  failure before its final chunk was ever sent (createUploadSession failed, even with an unknown
  outcome; a chunk was refused and the session cancelled, ...): only the PUT carrying the last byte
  creates the attachment, so without it none can exist, whatever happened to the session itself.
* UNCONFIRMED: anything else on the single POST (an error with `outcome_unknown` set, whatever its
  status; 408, 5xx, timeout, connection loss, a RateLimitError after any of those), or once the
  final chunk has been sent (ANY error: the transport retries an idempotent PUT after 502-504 and
  timeouts, so even a 404 proves nothing), and a 2xx without an attachment id (raised as
  UnconfirmedAttachmentError). Ambiguity sticks: after an unconfirmed outcome, any later failure of
  that attachment is unconfirmed too, until an upload of it succeeds.
upload() stops at the first failure and re-raises it after recording it; the attachments after it
are not attempted and keep their state (pending, or unconfirmed for one being attached again: it
becomes pending only right before its own attempt). Every attachment of the call is in
item.attachments either way.
"""

from __future__ import annotations

import base64
import json
import logging
import mimetypes
import re
import warnings
from collections.abc import Iterable
from dataclasses import dataclass
from typing import Any
from urllib.parse import unquote

from ..errors import (
    EWSError,
    EwsGraphError,
    GraphHTTPError,
    RateLimitError,
    TransportError,
    UnconfirmedAttachmentError,
    UnsupportedFeature,
)
from . import _api
from ._models import (
    ATTACHED,
    FILE_TYPE,
    ITEM_TYPE,
    PENDING,
    UNCONFIRMED,
    Attachment,
    AttachmentId,
    FileAttachment,
    ItemAttachment,
    _parse_time,
)

log = logging.getLogger("ewsgraph.attachments")

INLINE_LIMIT = 2_500_000
SESSION_THRESHOLD = 3_000_000
CHUNK_SIZE = 12 * 320 * 1024
MAX_ATTACHMENT_SIZE = 150 * 1024 * 1024
MAX_RESUMES = 3
MAX_RESTARTS = 1
SESSION_GONE = frozenset({401, 403, 404, 410})

# An item attachment is created with one JSON request (POST .../attachments, or inline in sendMail and
# POST /messages): Graph caps a request at 4 MB, and an upload session takes files only (HTTP 405
# ErrorAttachmentSessionIsSupportedOnlyForFileAttachments, checked on a tenant 12.11.2026). Its JSON
# counts 3/4 of its length against INLINE_LIMIT, the share base64 file bytes have there.
ITEM_JSON_LIMIT = 4_000_000
MESSAGE_TYPE = "#microsoft.graph.message"
EVENT_TYPE = "#microsoft.graph.event"
CONTACT_TYPE = "#microsoft.graph.contact"  # attaches inline in POST /messages (checked 14.11.2026)

_LOCATION_ODATA = re.compile(r"attachments\('([^']+)'\)", re.IGNORECASE)
_LOCATION_PATH = re.compile(r"/attachments/([^/?#]+)", re.IGNORECASE)


# --- validation ----------------------------------------------------------------------------------


@dataclass(frozen=True)
class _ItemBody:
    """The Graph JSON of one item attachment, built when it is checked, and its encoded length."""

    json: dict[str, Any]
    size: int


def check_attachable(att: Any) -> None:
    """TypeError for non-attachments; UnsupportedFeature for kinds Graph cannot create.

    An ItemAttachment's item is checked here when it is set; the rest (its own attachments, its
    size) when the attachment is about to be sent (_item_body).
    """
    if isinstance(att, FileAttachment):
        return
    if isinstance(att, ItemAttachment):
        if att._content_id is not None or att._content_location is not None:
            raise UnsupportedFeature(
                f"{att.name!r}: Graph's itemAttachment has no content_id or content_location.",
                reason="Graph carries contentId and contentLocation on file attachments only.",
            )
        if att._item is not None:
            _graph_item_type(att._item)
        elif att.attachment_id is None:
            raise ValueError(f"{att!r} has no item")
        return
    if isinstance(att, Attachment):
        raise UnsupportedFeature(
            f"Attaching a {att.graph_type or 'generic'} attachment is not supported.",
            reason="Graph creates file and item attachments; ewsgraph has no class for the others.",
        )
    raise TypeError(f"Expected a FileAttachment or an ItemAttachment, not {type(att).__name__}")


def _graph_item_type(item: Any) -> str:
    """The @odata.type of the item Graph is to attach. TypeError / UnsupportedFeature otherwise."""
    from ..items import CalendarItem, Contact, Message, _Item

    if not isinstance(item, _Item):
        raise TypeError(f"'item' {item!r:.60} must be of type Item")
    if isinstance(item, Message):
        return MESSAGE_TYPE
    if isinstance(item, CalendarItem):
        return EVENT_TYPE
    if isinstance(item, Contact):
        return CONTACT_TYPE
    raise UnsupportedFeature(
        f"Attaching a {type(item).__name__} is not supported: Graph attaches messages, events and contacts.",
        reason="Graph creates a meeting message only by sending the meeting; as an attachment it "
        "would arrive as a plain message.",
        replacement="ItemAttachment(item=<the meeting's CalendarItem>), or forward() the meeting message",
    )


def _item_body(att: ItemAttachment) -> _ItemBody:
    """Graph's itemAttachment JSON for `att`, after every check that needs no write request.

    A saved item's attachments are listed first (one GET, kept): Graph drops the attachments of an
    attached item without an error (POST answers 201, the item has none; checked on a tenant
    12.11.2026), so an item that has any is refused rather than sent without them.
    """
    item = att.item  # a saved attachment being copied reads its item here
    if item is None:
        raise ValueError(f"{att!r} has no item")
    graph_type = _graph_item_type(item)
    count = _own_attachments(item)
    if count:
        raise UnsupportedFeature(
            f"{att.name!r}: Graph drops the attachments of an attached item, and this "
            f"{type(item).__name__} has {count if count > 0 else 'some'}.",
            reason="POST .../attachments with an itemAttachment answers 201 and stores the item without "
            "its attachments (checked on a tenant 12.11.2026).",
            replacement=(
                "attach the message's MIME as a file: FileAttachment(name='message.eml', "
                "content=item.mime_content, content_type='message/rfc822'), or forward() it"
            ) if graph_type == MESSAGE_TYPE else None,
        )
    payload = item.to_graph()
    payload["@odata.type"] = graph_type
    body: dict[str, Any] = {"@odata.type": ITEM_TYPE, "name": att.name, "item": payload,
                            "isInline": bool(att.is_inline)}
    if att.content_type is not None:
        body["contentType"] = att.content_type
    size = len(json.dumps(body, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    if size > ITEM_JSON_LIMIT:
        raise ValueError(
            f"{att.name!r} is {size} bytes as Graph JSON; Graph creates an item attachment with one "
            f"request of up to 4 MB ({ITEM_JSON_LIMIT} bytes here), and upload sessions take files only"
        )
    return _ItemBody(body, size)


def _own_attachments(item: Any) -> int:
    """How many attachments the item has (a saved message or event: one GET, kept).

    An item without an attachments list that Graph reported with attachments counts -1.
    """
    if callable(getattr(item, "_attachment_state", None)):
        return len(item.attachments)
    from ..items import Contact

    if isinstance(item, Contact):
        return 0  # Graph's contacts have no attachments
    return -1 if getattr(item, "has_attachments", None) else 0


def _weight(content: bytes | _ItemBody) -> int:
    """Bytes counted against INLINE_LIMIT: a file's raw size, 3/4 of an item's JSON."""
    return content.size * 3 // 4 if isinstance(content, _ItemBody) else len(content)


def _checked(attachments: Iterable[Any]) -> list[tuple[Attachment, bytes | _ItemBody]]:
    """Validate every attachment before any request; return (attachment, content) pairs.

    The content is a file's bytes, or an item attachment's Graph JSON (_ItemBody).
    """
    if isinstance(attachments, Attachment):
        raise TypeError("Pass a list of attachments, not a single attachment")
    result: list[tuple[Attachment, bytes | _ItemBody]] = []
    for att in attachments:
        check_attachable(att)
        if not isinstance(att.name, str) or not att.name:
            raise ValueError(f"{att!r} needs a name: Graph requires one for every attachment")
        if isinstance(att, ItemAttachment):
            result.append((att, _item_body(att)))
            continue
        content = att.content
        if content is None:
            raise ValueError(f"{att!r} has no content")
        if len(content) > MAX_ATTACHMENT_SIZE:
            raise ValueError(
                f"{att.name!r} is {len(content)} bytes; Graph attaches files up to 150 MB"
            )
        result.append((att, content))
    return result


def _content_type(att: FileAttachment) -> str:
    """exchangelib clean(): guess from the name, else application/octet-stream; stored on the object."""
    if att.content_type is None:
        att.content_type = mimetypes.guess_type(att.name)[0] or "application/octet-stream"
    return att.content_type


def _file_json(att: FileAttachment, content: bytes) -> dict[str, Any]:
    data: dict[str, Any] = {
        "@odata.type": FILE_TYPE,
        "name": att.name,
        "contentType": _content_type(att),
        "contentBytes": base64.b64encode(content).decode("ascii"),
        "isInline": bool(att.is_inline),
    }
    if att.content_id is not None:
        data["contentId"] = att.content_id
    return data


def _json(att: Attachment, content: bytes | _ItemBody) -> dict[str, Any]:
    if isinstance(content, _ItemBody):
        return content.json
    return _file_json(att, content)  # type: ignore[arg-type]


# --- public contract (OWNERSHIP.md "Attachments (D4) <-> send (D2)") ----------------------------


def needs_upload(attachments: Iterable[Any]) -> bool:
    """True when the attachments cannot all ride inline in one JSON request (total > INLINE_LIMIT).

    Raises (before any write request) for attachments that cannot be sent at all: TypeError,
    UnsupportedFeature (an item Graph cannot attach, or one with attachments of its own),
    ValueError (no name, no content or item, a file over 150 MiB, an item over 4 MB of JSON).
    """
    return sum(_weight(content) for _, content in _checked(attachments)) > INLINE_LIMIT


def validate(attachments: Iterable[Any]) -> None:
    """Every check needs_upload() makes, for an item whose attachments always go after it is created
    (an event: Graph drops attachments sent inline with POST /events)."""
    _checked(attachments)


def inline_payload(attachments: Iterable[Any]) -> list[dict[str, Any]]:
    """Graph file / item attachment objects for message["attachments"]. ValueError if needs_upload."""
    checked = _checked(attachments)
    total = sum(_weight(content) for _, content in checked)
    if total > INLINE_LIMIT:
        raise ValueError(
            f"Attachments total {total} bytes, over INLINE_LIMIT ({INLINE_LIMIT}): "
            "save the item and upload() them instead"
        )
    return [_json(att, content) for att, content in checked]


def upload(item: Any, attachments: Iterable[Any]) -> None:
    """Create attachments on a saved item (item.id set): small ones by POST, large by upload session.

    Every attachment is validated before the first request, then all of them join item.attachments.
    Each one's outcome is recorded (see the module docstring): on success it carries attachment_id.
    The first failure stops the call and is re-raised after it is recorded; those after it keep
    their state. An unconfirmed attachment is uploaded again after a warning that it may be a
    duplicate; it stays unconfirmed if an earlier failure stops the call before its own attempt.
    """
    upload_checked(item, prepare(item, attachments))


def prepare(item: Any, attachments: Iterable[Any]) -> list[tuple[Attachment, bytes | _ItemBody]]:
    """Every check upload() makes before its first request; (attachment, content) pairs, no duplicates."""
    if isinstance(attachments, Attachment):
        raise TypeError("Pass a list of attachments, not a single attachment")
    atts: list[Any] = []
    for att in attachments:
        if not any(att is seen for seen in atts):
            atts.append(att)
    for att in atts:
        check_attachable(att)
        if att.attachment_id is not None or (att.parent_item is item and att._state == ATTACHED):
            raise ValueError(f"{att!r} has already been created")
        if att.parent_item is not None and att.parent_item is not item:
            raise ValueError(f"{att!r} belongs to another item")
    _api.attachments_path(item)  # ValueError for an unsaved item or one without account
    return _checked(atts)


def upload_checked(item: Any, checked: list[tuple[Attachment, bytes | _ItemBody]]) -> None:
    """upload() after prepare(): register every attachment on the item, then upload them in order.

    The duplicate warning for an unconfirmed attachment comes before the first request; its state
    changes only right before its own attempt, so one an earlier failure leaves unattempted stays
    unconfirmed (and send() keeps refusing it).
    """
    path = _api.attachments_path(item)
    register = getattr(item, "_register_attachment", None)
    for att, _ in checked:
        if att._state == UNCONFIRMED:
            warnings.warn(
                f"Attachment {att.name!r} may already be on item {item.id}: its last upload had no "
                "definite outcome. Uploading it again may create a duplicate.",
                UserWarning,
                stacklevel=3,
            )
        att.parent_item = item
        if callable(register):
            register(att)
    for att, content in checked:
        if att._state == UNCONFIRMED:
            att._state = PENDING  # _ambiguous stays set: a failure of this retry proves nothing
        _upload_one(item, path, att, content)


def _definite_post_failure(exc: BaseException) -> bool:
    """True when the failed single POST .../attachments certainly created nothing.

    An error flagged `outcome_unknown` (the transport's verdict: Graph may have acted) never is,
    whatever its status. A RateLimitError is judged by the last error the transport gave up on.
    """
    if getattr(exc, "outcome_unknown", False):
        return False
    if isinstance(exc, RateLimitError):
        return exc.last_error is None or _definite_post_failure(exc.last_error)
    return isinstance(exc, GraphHTTPError) and 400 <= exc.status < 500 and exc.status != 408


def _upload_one(item: Any, path: str, att: Attachment, content: bytes | _ItemBody) -> None:
    small = isinstance(content, _ItemBody) or len(content) < SESSION_THRESHOLD
    body = _json(att, content) if small else None
    progress = _Progress()
    try:
        if body is not None:
            attachment_id = _post(item, path, att, body)
        else:
            attachment_id = _upload_session(item, path, att, content, progress)  # type: ignore[arg-type]
    except BaseException as exc:
        if small:
            definite = _definite_post_failure(exc)
        else:  # only the PUT with the last byte creates it (an unknown createUploadSession cannot)
            definite = not progress.final_sent
        if definite and not att._ambiguous:
            att._state = PENDING
        else:
            _unconfirmed(item, att, type(exc).__name__)
        raise
    if attachment_id is None:
        _unconfirmed(item, att, "Graph answered 2xx without an attachment id")
        raise UnconfirmedAttachmentError((str(att.name),), item.id)
    att.attachment_id = attachment_id
    att._state, att._ambiguous = ATTACHED, False


def _unconfirmed(item: Any, att: Attachment, reason: str) -> None:
    att._state, att._ambiguous = UNCONFIRMED, True
    log.warning("Upload of attachment %r to item %s had no definite outcome (%s); it is unconfirmed",
                att.name, item.id, reason)


# --- small: one POST ----------------------------------------------------------------------------


def _post(item: Any, path: str, att: Attachment, body: dict[str, Any]) -> AttachmentId | None:
    response = _api.send(item, "POST", path, json=body, permission=_api.WRITE)
    data = response.json if isinstance(response.json, dict) else {}
    if data.get("size") is not None:
        att.size = data["size"]
    if data.get("lastModifiedDateTime"):
        att.last_modified_time = _parse_time(data["lastModifiedDateTime"])
    if isinstance(data.get("id"), str) and data["id"]:
        return AttachmentId(data["id"])
    return None


# --- large: upload session ----------------------------------------------------------------------


class _Progress:
    """What one upload of a large attachment has done so far."""

    __slots__ = ("final_sent",)

    def __init__(self) -> None:
        self.final_sent = False  # a PUT carrying the last byte was attempted, in any session


class _SessionGone(Exception):
    def __init__(self, error: GraphHTTPError):
        super().__init__(str(error))
        self.error = error


def _upload_session(item: Any, path: str, att: FileAttachment, content: bytes, progress: _Progress) -> Any:
    restarts = 0
    while True:
        url = _create_session(item, path, att, content)
        try:
            attachment_id = _send_chunks(item, url, content, progress)
        except _SessionGone as gone:
            if restarts >= MAX_RESTARTS:
                raise gone.error from None
            restarts += 1
            log.warning(
                "Upload session for %r ended (HTTP %s) before the last chunk; starting a new one",
                att.name, gone.error.status,
            )
            continue
        return attachment_id


def _create_session(item: Any, path: str, att: FileAttachment, content: bytes) -> str:
    attachment_item: dict[str, Any] = {
        "attachmentType": "file",
        "name": att.name,
        "size": len(content),
        "contentType": _content_type(att),
        "isInline": bool(att.is_inline),
    }
    if att.content_id is not None:
        attachment_item["contentId"] = att.content_id
    response = _api.send(
        item, "POST", f"{path}/createUploadSession", json={"AttachmentItem": attachment_item},
        permission=_api.WRITE,
    )
    url = (response.json or {}).get("uploadUrl") if isinstance(response.json, dict) else None
    if not isinstance(url, str) or not url.lower().startswith("https://"):
        raise EwsGraphError(f"createUploadSession for {att.name!r} returned no https uploadUrl")
    return url


def _send_chunks(item: Any, url: str, content: bytes, progress: _Progress) -> str | None:
    """PUT the content from byte 0; returns the attachment id from the final answer (or None)."""
    total = len(content)
    offset = 0
    resumes = 0
    while True:
        end = min(offset + CHUNK_SIZE, total)  # exclusive
        last = end == total
        if last:
            progress.final_sent = True  # from here on, no failure can prove the file is not attached
        try:
            response = _api.send_session(
                item,
                "PUT",
                url,
                content=content[offset:end],
                headers={
                    "Content-Range": f"bytes {offset}-{end - 1}/{total}",
                    "Content-Type": "application/octet-stream",
                },
            )
        except RateLimitError:
            _cancel(item, url)
            raise
        except GraphHTTPError as exc:
            if exc.status in SESSION_GONE:
                if progress.final_sent:  # the session may have completed: a new one could attach twice
                    raise
                raise _SessionGone(exc) from exc
            if exc.status != 416 and exc.status < 500:
                _cancel(item, url)
                raise
            offset = _resume(item, url, exc, resumes, total)
            resumes += 1
            continue
        except TransportError as exc:  # network failure the transport did not (or could not) retry
            offset = _resume(item, url, exc, resumes, total)
            resumes += 1
            continue

        if response.status == 201:
            return _attachment_id(response)
        next_offset = _next_offset(response.json)
        if next_offset is None:
            if last:
                return _attachment_id(response)
            next_offset = end
        if next_offset <= offset:  # the session asks for bytes we already sent before this chunk
            if resumes >= MAX_RESUMES:
                _cancel(item, url)
                raise EwsGraphError(f"Upload session made no progress at byte {offset} of {total}")
            resumes += 1
        if next_offset >= total:
            _cancel(item, url)
            raise EwsGraphError(f"Upload session expects byte {next_offset} of a {total}-byte file")
        offset = next_offset


def _resume(item: Any, url: str, error: Exception, resumes: int, total: int) -> int:
    """Where to continue after a failed chunk: the session's first nextExpectedRange, or raise."""
    if resumes >= MAX_RESUMES:
        _cancel(item, url)
        raise error
    try:
        status = _api.send_session(item, "GET", url)
    except EWSError:
        _cancel(item, url)
        raise error from None
    next_offset = _next_offset(status.json)
    if next_offset is None or next_offset >= total:
        _cancel(item, url)
        raise error
    log.warning("Chunk upload failed (%s); resuming at byte %d", type(error).__name__, next_offset)
    return next_offset


def _cancel(item: Any, url: str) -> None:
    try:
        _api.send_session(item, "DELETE", url)
    except EWSError as exc:  # best effort: the session expires on its own
        log.debug("Could not cancel upload session: %s", type(exc).__name__)


def _next_offset(body: Any) -> int | None:
    """First start of nextExpectedRanges: ["3932160-"], ["3932160"] or ["0-1023", ...]."""
    if not isinstance(body, dict):
        return None
    ranges = body.get("nextExpectedRanges")
    if not isinstance(ranges, list) or not ranges:
        return None
    first = str(ranges[0]).strip().split("-", 1)[0]
    return int(first) if first.isdigit() else None


def _header(headers: Any, name: str) -> str | None:
    for key, value in (headers or {}).items():
        if key.lower() == name:
            return value
    return None


def _attachment_id(response: Any) -> AttachmentId | None:
    """Location: .../Messages('...')/Attachments('<id>'), or a JSON id when Graph sends a body."""
    location = _header(response.headers, "location")
    if location:
        matches = _LOCATION_ODATA.findall(location) or _LOCATION_PATH.findall(location)
        if matches:
            return AttachmentId(unquote(matches[-1]))
    if isinstance(response.json, dict) and isinstance(response.json.get("id"), str) and response.json["id"]:
        return AttachmentId(response.json["id"])
    return None
