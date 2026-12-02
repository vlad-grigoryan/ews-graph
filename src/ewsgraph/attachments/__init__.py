"""Attachments (stream D4): exchangelib's FileAttachment / ItemAttachment on Microsoft Graph.

Contract with send (OWNERSHIP.md "Wave 2", D2 codes against these names):
- FileAttachment(name, content, content_type=None, is_inline=False, content_id=None); after an
  upload it carries attachment_id.
- ItemAttachment(name, item=<Message or CalendarItem>): the item goes as Graph JSON, inline or by one
  POST (never an upload session); see ._models.ItemAttachment and ._upload.check_attachable.
- INLINE_LIMIT: total raw bytes that may go inline in one JSON request (sendMail, POST /messages).
- needs_upload(attachments) -> bool
- inline_payload(attachments) -> list[dict]   (ValueError if needs_upload)
- upload(item, attachments) -> None           (item.id set; POST or upload session per attachment)
- validate(attachments) -> None              (needs_upload's checks, for events: always uploaded)

Sizes, chunking, the failure policy of upload sessions and how each outcome becomes attached /
pending / unconfirmed (OWNERSHIP.md "Wave 2 fix pass"): see ._upload. Item side (item.attachments,
attach, detach, and the methods send() calls): ewsgraph.items._attachments.AttachmentsMixin.
"""

from ._models import Attachment, AttachmentId, FileAttachment, ItemAttachment, attachment_from_graph
from ._upload import (
    CHUNK_SIZE,
    INLINE_LIMIT,
    MAX_ATTACHMENT_SIZE,
    SESSION_THRESHOLD,
    inline_payload,
    needs_upload,
    upload,
    validate,
)

__all__ = [
    "CHUNK_SIZE",
    "INLINE_LIMIT",
    "MAX_ATTACHMENT_SIZE",
    "SESSION_THRESHOLD",
    "Attachment",
    "AttachmentId",
    "FileAttachment",
    "ItemAttachment",
    "attachment_from_graph",
    "inline_payload",
    "needs_upload",
    "upload",
    "validate",
]
