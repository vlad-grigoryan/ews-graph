"""exchangelib's attachment classes on Graph: FileAttachment (v0.1), ItemAttachment (v0.2).

Names and laziness follow exchangelib 5.6 (exchangelib/attachments.py): `content` of a saved
attachment is fetched on first access and kept; `fp` gives a file-like object; `attach()` and
`detach()` act through `parent_item`.

Upload state of an attachment on its parent item (OWNERSHIP.md "Wave 2 fix pass", "Attachment states"):
- ATTACHED: Graph returned its attachment id, or it went inline in a 2xx sendMail / POST messages.
- PENDING: not on the server and known not to be; the next send()/save() uploads it.
- UNCONFIRMED: the last upload had no definite answer; it may or may not be on the server. Never
  resolved automatically: send() refuses the draft until the caller detach()es it or attach()es it again.
The state describes the message the parent's current id names; an item without an id has nothing on
the server, so there every attachment counts as pending.
"""

from __future__ import annotations

import base64
import binascii
import io
from collections.abc import Mapping
from typing import Any

from ..errors import EwsGraphError, IncompleteDownloadError, UnsupportedFeature, UnsupportedField
from ..fields import EWSDateTime
from . import _api

FILE_TYPE = "#microsoft.graph.fileAttachment"
ITEM_TYPE = "#microsoft.graph.itemAttachment"

_DETAILS = (("content_id", "contentId"), ("content_location", "contentLocation"))

PENDING = "pending"
ATTACHED = "attached"
UNCONFIRMED = "unconfirmed"


class AttachmentId(str):
    """exchangelib's AttachmentId as a str: both `att.attachment_id == "AAMk..."` and `.id` work.

    Graph has no root item id / changekey on attachments; root_id and root_changekey stay None,
    which is also what exchangelib leaves on an attachment after attach().
    """

    def __new__(cls, id: str, root_id: str | None = None, root_changekey: str | None = None):
        if not isinstance(id, str) or not id:
            raise ValueError(f"AttachmentId needs a non-empty str id, not {id!r}")
        from .._ids import to_ews

        obj = super().__new__(cls, to_ews(id))  # EWS's form, as exchangelib gives it (ewsgraph._ids)
        obj.root_id = to_ews(root_id)
        obj.root_changekey = root_changekey
        return obj

    @property
    def id(self) -> str:
        return str(self)

    def __repr__(self) -> str:
        return f"AttachmentId({str(self)!r})"


def _as_attachment_id(value: Any) -> AttachmentId | None:
    if value is None or isinstance(value, AttachmentId):
        return value
    if isinstance(value, str):
        return AttachmentId(value)
    raise TypeError(f"attachment_id must be a str or AttachmentId, not {type(value).__name__}")


def _as_bytes(value: Any) -> bytes:
    if isinstance(value, bytes):
        return value
    if isinstance(value, (bytearray, memoryview)):
        return bytes(value)
    raise TypeError(f"'content' {value!r:.60} must be of type {bytes}")


def _decode(text: Any) -> bytes:
    if not isinstance(text, str):
        raise EwsGraphError(f"Graph returned contentBytes of type {type(text).__name__}, not base64 text")
    try:
        return base64.b64decode(text, validate=True)
    except (binascii.Error, ValueError) as exc:
        raise EwsGraphError(f"Graph returned contentBytes that are not valid base64: {exc}") from exc


class Attachment:
    """Base of FileAttachment and ItemAttachment (exchangelib name).

    Graph types other than file and item attachments (referenceAttachment: a link to a cloud file)
    come back as plain Attachment objects with their metadata and `graph_type`; they have no content.
    """

    _GRAPH_HAS_DETAILS = False  # contentId / contentLocation exist on Graph's fileAttachment only

    def __init__(
        self,
        name: str | None = None,
        content_type: str | None = None,
        is_inline: bool | None = False,
        content_id: str | None = None,
        *,
        attachment_id: str | AttachmentId | None = None,
        content_location: str | None = None,
        size: int | None = None,
        last_modified_time: Any = None,
        parent_item: Any = None,
    ):
        self.parent_item = parent_item
        self.attachment_id = attachment_id
        self.name = name
        self.content_type = content_type
        self.is_inline = is_inline
        self._content_id = content_id
        self._content_location = content_location
        self.size = size  # computed by Graph (includes MIME overhead); None until Graph reported it
        self.last_modified_time = last_modified_time
        self.graph_type: str | None = None  # @odata.type when the attachment was read from Graph
        self._from_graph = False
        self._pending_details: set[str] = set()  # detail fields Graph has not sent yet
        self._state = PENDING  # upload state on parent_item: PENDING, ATTACHED or UNCONFIRMED
        self._ambiguous = False  # an upload had no definite outcome: a later failure proves nothing

    # --- identity -------------------------------------------------------------------------------

    @property
    def attachment_id(self) -> AttachmentId | None:
        return self._attachment_id

    @attachment_id.setter
    def attachment_id(self, value: Any) -> None:
        self._attachment_id = _as_attachment_id(value)

    # --- detail fields (fileAttachment only on Graph) -----------------------------------------

    def _detail(self, name: str) -> Any:
        if self._from_graph and not self._GRAPH_HAS_DETAILS:
            raise UnsupportedField(
                type(self).__name__,
                name,
                reason=f"Graph's {self.graph_type or 'attachment'} has no {name} (only fileAttachment has).",
            )
        if name in self._pending_details:
            self._load_details()
        return getattr(self, f"_{name}")

    def _set_detail(self, name: str, value: Any) -> None:
        self._pending_details.discard(name)
        setattr(self, f"_{name}", value)

    @property
    def content_id(self) -> str | None:
        return self._detail("content_id")

    @content_id.setter
    def content_id(self, value: str | None) -> None:
        self._set_detail("content_id", value)

    @property
    def content_location(self) -> str | None:
        return self._detail("content_location")

    @content_location.setter
    def content_location(self, value: str | None) -> None:
        self._set_detail("content_location", value)

    def _load_details(self) -> None:  # pragma: no cover - only FileAttachment has pending details
        self._pending_details.clear()

    # --- server side, through the parent item (exchangelib Attachment.attach/detach) ----------

    def _parent_with_account(self) -> Any:
        parent = self.parent_item
        if parent is None or getattr(parent, "account", None) is None:
            raise ValueError(f"Parent item {parent} must have an account")
        return parent

    def attach(self) -> None:
        """Create this attachment on its (saved) parent item now (an unconfirmed one: warns, retries)."""
        if self.attachment_id:
            raise ValueError("This attachment has already been created")
        parent = self._parent_with_account()
        if not getattr(parent, "id", None):
            raise ValueError(f"Parent item {parent} must be saved first; or use item.attach(attachment)")
        from ._upload import upload

        upload(parent, [self])

    def detach(self) -> None:
        """Delete this attachment from its parent item on the server."""
        if not self.attachment_id:
            raise ValueError("This attachment has not been created")
        parent = self._parent_with_account()
        if callable(getattr(parent, "_attachment_state", None)):
            parent.detach(self)
            return
        _api.delete(parent, self.attachment_id)
        self.parent_item = None
        self.attachment_id = None
        self._state, self._ambiguous = PENDING, False

    def _fields_repr(self) -> list[str]:
        return [
            f"name={self.name!r}",
            f"content_type={self.content_type!r}",
            f"size={self.size!r}",
            f"is_inline={self.is_inline!r}",
            f"attachment_id={self.attachment_id!r}",
        ]

    def __repr__(self) -> str:
        return f"{type(self).__name__}({', '.join(self._fields_repr())})"


class _ContentReader:
    """`with attachment.fp as fp:` (exchangelib's FileAttachmentIO usage). Reads the whole content."""

    def __init__(self, attachment: FileAttachment):
        self._attachment = attachment
        self._buffer: io.BytesIO | None = None

    def __enter__(self) -> io.BytesIO:
        content = self._attachment.content
        if content is None:
            raise ValueError(f"{self._attachment!r} has no content")
        self._buffer = io.BytesIO(content)
        return self._buffer

    def __exit__(self, *exc_info: object) -> None:
        if self._buffer is not None:
            self._buffer.close()
            self._buffer = None


class FileAttachment(Attachment):
    """A file attached to an item. `content` is bytes; Graph's fileAttachment.contentBytes.

    FileAttachment(name, content, content_type=None, is_inline=False, content_id=None), plus the
    exchangelib keyword fields. content_type None is guessed from the name when the attachment is
    sent (exchangelib's clean()). Inline images: is_inline=True and content_id referenced as
    "cid:<content_id>" in an HTMLBody.
    """

    _GRAPH_HAS_DETAILS = True

    def __init__(
        self,
        name: str | None = None,
        content: bytes | None = None,
        content_type: str | None = None,
        is_inline: bool | None = False,
        content_id: str | None = None,
        *,
        attachment_id: str | AttachmentId | None = None,
        content_location: str | None = None,
        size: int | None = None,
        last_modified_time: Any = None,
        is_contact_photo: bool | None = None,
        parent_item: Any = None,
    ):
        if is_contact_photo:
            raise UnsupportedFeature(
                "FileAttachment(is_contact_photo=True) has no Microsoft Graph equivalent.",
                reason="Graph file attachments carry no contact-photo flag.",
                replacement="the contact photo API: PUT /users/{mailbox}/contacts/{id}/photo/$value",
            )
        super().__init__(
            name,
            content_type,
            is_inline,
            content_id,
            attachment_id=attachment_id,
            content_location=content_location,
            size=size,
            last_modified_time=last_modified_time,
            parent_item=parent_item,
        )
        self._content = None if content is None else _as_bytes(content)

    @property
    def content(self) -> bytes | None:
        """The bytes. For a saved attachment they are downloaded on first access, then kept."""
        if self._content is None and self.attachment_id is not None:
            self._content = self._download()
        return self._content

    @content.setter
    def content(self, value: bytes) -> None:
        self._content = _as_bytes(value)

    @property
    def fp(self) -> _ContentReader:
        return _ContentReader(self)

    @property
    def is_contact_photo(self) -> bool:
        raise UnsupportedField(
            "FileAttachment",
            "is_contact_photo",
            reason="Graph file attachments carry no contact-photo flag.",
            replacement="the contact photo API: GET /users/{mailbox}/contacts/{id}/photo",
        )

    def _saved_parent(self) -> Any:
        parent = self._parent_with_account()
        if not getattr(parent, "id", None):
            raise ValueError(f"Parent item {parent} has no id; cannot download attachment content")
        return parent

    def _download(self) -> bytes:
        """GET .../attachments/{id}/$value (raw bytes, no base64 inflation).

        If the transport parsed the body as JSON (an attachment whose own type is JSON), the raw
        bytes are gone, so the entity is fetched instead and its contentBytes decoded. The same when
        Graph kept cutting the download short (`_download`): base64 inside JSON cannot be cut and
        still parse, and a file that really ends with a Graph error object comes back whole.
        """
        parent = self._saved_parent()
        try:
            response = _api.get_value(parent, self.attachment_id, what=f"attachment {self.name!r}")
        except IncompleteDownloadError:
            response = None
        if response is not None and response.json is None:
            return bytes(response.content or b"")
        content = self._load_entity(parent)
        if content is None:
            raise EwsGraphError(f"Graph returned no contentBytes for attachment {self.name!r}")
        return content

    def _load_details(self) -> None:
        self._load_entity(self._saved_parent())

    def _load_entity(self, parent: Any) -> bytes | None:
        """GET .../attachments/{id}: fills the pending detail fields; returns contentBytes decoded."""
        data = _api.get_json(parent, self.attachment_id)
        for name, key in _DETAILS:
            if name in self._pending_details:
                setattr(self, f"_{name}", data.get(key))
        self._pending_details.clear()
        if data.get("contentBytes") is None:
            return None
        content = _decode(data["contentBytes"])
        if self._content is None:
            self._content = content
        return content

    def _copy_for(self, parent_item: Any) -> FileAttachment:
        """A new, unsaved FileAttachment with this one's content, for attaching to another item."""
        if self._pending_details:
            self._load_details()  # one GET gives the content and the details
        return FileAttachment(
            name=self.name,
            content=self.content,
            content_type=self.content_type,
            is_inline=self.is_inline,
            content_id=self._content_id,
            parent_item=parent_item,
        )


class ItemAttachment(Attachment):
    """An item attached to an item: Graph's itemAttachment.

    ItemAttachment(name=..., item=<Message or CalendarItem>), as in exchangelib. `item` of a saved
    attachment is read on first access with one GET .../attachments/{id}?$expand=<the item>, then
    kept (exchangelib does one GetAttachment). It comes back as a Message (a meeting message as its
    exchangelib class) or a CalendarItem with the parent's account, no id and no folder, and with its
    own attachments, contents included: Graph sends them in the same answer. Its mime_content is one
    GET .../attachments/{id}/$value. Graph cannot read an item attached to an attached item (it
    expands two levels at most and the nested entry has no usable link): that `item` raises
    UnsupportedFeature, and the MIME of the outer attached message carries it. An attached contact
    raises UnsupportedFeature until Contact arrives (v0.2). All checked on a tenant 12.11.2026.

    Creating one (attach(), send(), save()) sends the item's fields as Graph JSON; the checks before
    any request are in ewsgraph.attachments._upload.check_attachable.
    """

    def __init__(
        self,
        name: str | None = None,
        item: Any = None,
        content_type: str | None = None,
        is_inline: bool | None = False,
        content_id: str | None = None,
        *,
        attachment_id: str | AttachmentId | None = None,
        content_location: str | None = None,
        size: int | None = None,
        last_modified_time: Any = None,
        parent_item: Any = None,
    ):
        super().__init__(
            name,
            content_type,
            is_inline,
            content_id,
            attachment_id=attachment_id,
            content_location=content_location,
            size=size,
            last_modified_time=last_modified_time,
            parent_item=parent_item,
        )
        self._item = item  # exchangelib checks the type only when the attachment is created
        self._raw_item: Mapping[str, Any] | None = None  # Graph's item, when the entity was expanded

    @property
    def item(self) -> Any:
        """The attached item. A saved attachment's is read from Graph on first access, then kept."""
        if self._item is None and self._raw_item is not None:
            account = self._parent_with_account().account
            self._item = _item_from_graph(self._raw_item, account=account, attachment=self)
            self._raw_item = None
        elif self._item is None and self.attachment_id is not None:
            self._item = self._load_item()
        return self._item

    @item.setter
    def item(self, value: Any) -> None:
        from ..items import _Item

        if not isinstance(value, _Item):
            raise TypeError(f"'item' {value!r:.60} must be of type Item")
        self._item, self._raw_item = value, None

    def _saved_parent(self) -> Any:
        parent = self._parent_with_account()
        if getattr(parent, "id", None):
            return parent
        if getattr(parent, "_attached_to", None) is not None:
            raise UnsupportedFeature(
                f"Graph cannot read the item inside {self.name!r}: it is attached to an attached item.",
                reason=(
                    "Graph expands an attachment's item two levels deep at most, and the entry of an "
                    "item attached to an attached item has no usable link (checked on a tenant 12.11.2026)."
                ),
                replacement="the outer attached message's MIME, which includes it: outer.item.mime_content",
            )
        raise ValueError(f"Parent item {parent} has no id; cannot read the attached item")

    def _load_item(self) -> Any:
        parent = self._saved_parent()
        data = _api.get_json(parent, self.attachment_id, params={"$expand": _api.EXPAND_ITEM})
        raw = data.get("item")
        if not isinstance(raw, Mapping):
            raise EwsGraphError(f"Graph returned no item for attachment {self.name!r}")
        return _item_from_graph(raw, account=parent.account, attachment=self)

    def _mime(self) -> bytes:
        """The attached item as Graph renders it: GET .../attachments/{id}/$value (a message: MIME)."""
        response = _api.get_value(self._saved_parent(), self.attachment_id, what=f"attachment {self.name!r}")
        if response.json is not None:
            raise EwsGraphError(f"Graph returned JSON, not MIME, for the item in attachment {self.name!r}")
        return bytes(response.content or b"")

    def _copy_for(self, parent_item: Any) -> ItemAttachment:
        """A new, unsaved ItemAttachment with this one's item (read first if needed)."""
        return ItemAttachment(
            name=self.name,
            item=self.item,
            content_type=self.content_type,
            is_inline=self.is_inline,
            parent_item=parent_item,
        )


def _item_from_graph(data: Mapping[str, Any], *, account: Any, attachment: ItemAttachment) -> Any:
    """Graph's attached outlookItem -> Message (or a meeting class) / CalendarItem, with no id."""
    from ..items import CalendarItem, Contact, Message

    graph_type = str(data.get("@odata.type") or "")
    kind = graph_type.rsplit(".", 1)[-1].lower()
    if kind == "event":
        cls: Any = CalendarItem
    elif kind == "message" or kind.startswith("eventmessage"):
        cls = Message  # Message.from_graph picks MeetingRequest & co. by @odata.type
    elif kind == "contact":
        cls = Contact
    else:
        raise UnsupportedFeature(
            f"Graph attached a {graph_type or 'untyped'} item as {attachment.name!r}; ewsgraph reads "
            "attached messages and events.",
            reason="exchangelib's other item classes (tasks, posts) have no Graph equivalent in ewsgraph.",
            replacement="the item as text: GET .../messages/{id}/attachments/{attachment_id}/$value",
        )
    fields = {key: value for key, value in data.items() if key not in ("id", "changeKey")}
    item = cls.from_graph(fields, account=account, folder=None)  # Graph sends id "" for an attached item
    item._attached_to = attachment
    if data.get("hasAttachments") and not isinstance(data.get("attachments"), list):
        # An attached meeting message comes with hasAttachments true and no attachments array (checked
        # on a tenant 14.11.2026: an NDR's attached meeting request with a file). [] would be a lie.
        ical = "the attached event as iCalendar: GET .../attachments/{attachment_id}/$value"
        mime = "the attached item's MIME, which carries them: att.item.mime_content"
        item._attachment_state().unreadable = (
            f"Graph did not send the attachments of the {type(item).__name__} attached as "
            f"{attachment.name!r}.",
            "Graph's $expand of an attached meeting message reports hasAttachments but leaves out its "
            "attachments.",
            ical if cls is CalendarItem else mime,
        )
    return item


def _parse_time(value: Any) -> Any:
    if isinstance(value, str) and value:
        return EWSDateTime.from_string(value)
    return None


def attachment_from_graph(data: Mapping[str, Any], *, parent_item: Any = None) -> Attachment:
    """A Graph attachment entity -> FileAttachment / ItemAttachment / Attachment. Never raises on type.

    Without @odata.type (Graph sends it for every member of the polymorphic collection) the entity
    is read as a fileAttachment.
    """
    if not isinstance(data, Mapping):
        raise TypeError(f"Graph attachment must be a JSON object, not {type(data).__name__}")
    graph_type = data.get("@odata.type") or FILE_TYPE
    kind = str(graph_type).rsplit(".", 1)[-1].lower()
    cls: type[Attachment] = {"fileattachment": FileAttachment, "itemattachment": ItemAttachment}.get(
        kind, Attachment
    )
    raw_id = data.get("id")
    att = cls(
        name=data.get("name"),
        content_type=data.get("contentType"),
        is_inline=data.get("isInline"),
        attachment_id=raw_id if isinstance(raw_id, str) and raw_id else None,
        size=data.get("size"),
        last_modified_time=_parse_time(data.get("lastModifiedDateTime")),
        parent_item=parent_item,
    )
    att.graph_type = str(graph_type)
    att._from_graph = True
    if isinstance(att, FileAttachment):
        for name, key in _DETAILS:
            if key in data:
                setattr(att, f"_{name}", data[key])
            else:
                att._pending_details.add(name)
        if data.get("contentBytes") is not None:
            att._content = _decode(data["contentBytes"])
    if isinstance(att, ItemAttachment) and isinstance(data.get("item"), Mapping):
        att._raw_item = data["item"]  # the entity came with $expand=<the item>; converted on access
    att._state = ATTACHED  # it is on the server already
    return att
