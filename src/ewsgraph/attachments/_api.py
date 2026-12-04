"""Graph calls on the attachments of one item. Knows paths and permissions, not the models."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from .. import _download
from .._ids import path_id
from .._redaction import redact_url_queries
from ..contracts import GraphRequest, GraphResponse
from ..errors import ErrorAccessDenied, MissingPermission

READ = "Mail.Read"
WRITE = "Mail.ReadWrite"
# An event's attachments need the calendar permissions instead (Graph: event attachments are part of
# the event, Calendars.Read to read them, Calendars.ReadWrite to add or delete one).
_BY_COLLECTION = {"events": {READ: "Calendars.Read", WRITE: "Calendars.ReadWrite"}}

# Base `attachment` properties only. contentId/contentLocation belong to the derived fileAttachment
# type and contentBytes is the payload itself; FileAttachment loads them on first use.
LIST_SELECT = "id,name,contentType,size,isInline,lastModifiedDateTime"


def account_of(item: Any) -> Any:
    account = getattr(item, "account", None)
    if account is None:
        raise ValueError(f"{type(item).__name__} must have an account")
    return account


def permission_for(item: Any, permission: str) -> str:
    """READ or WRITE for this item's attachments: Mail.* on messages, Calendars.* on events."""
    collection = getattr(item, "_ATTACHMENT_PARENT", "messages")
    return _BY_COLLECTION.get(collection, {}).get(permission, permission)


def attachments_path(item: Any) -> str:
    """{mailbox_path}/messages/{id}/attachments (/events/ for an event). ValueError if not saved."""
    account = account_of(item)
    item_id = getattr(item, "id", None)
    if not item_id:
        raise ValueError(f"{type(item).__name__} has no id: save it before working with its attachments")
    collection = getattr(item, "_ATTACHMENT_PARENT", "messages")
    return f"{account.mailbox_path}/{collection}/{path_id(item_id)}/attachments"


def attachment_path(item: Any, attachment_id: str) -> str:
    return f"{attachments_path(item)}/{path_id(str(attachment_id))}"


def _missing_permission(exc: ErrorAccessDenied, permission: str, account: Any) -> MissingPermission:
    from ..items._permissions import permission_hint

    return MissingPermission(
        str(exc),
        required=(permission,),
        hint=permission_hint(account, permission),
        status=exc.status,
        code=exc.code,
        request_id=exc.request_id,
        headers=exc.headers,
        body=exc.body,
    )


def send(item: Any, method: str, path: str, *, permission: str, **kw: Any) -> GraphResponse:
    """One bearer-authenticated call about `item`'s mailbox. 403 -> MissingPermission.

    `permission` is READ or WRITE; an event's attachments name Calendars.* instead (permission_for).
    """
    account = account_of(item)
    try:
        return account.transport.send(GraphRequest(method, path, mailbox=account.primary_smtp_address, **kw))
    except MissingPermission:
        raise
    except ErrorAccessDenied as exc:
        raise _missing_permission(exc, permission_for(item, permission), account) from exc


def send_session(item: Any, method: str, url: str, **kw: Any) -> GraphResponse:
    """One call to a pre-authenticated upload-session URL: auth=False, URL used verbatim.

    The mailbox is still set so the transport books the bytes against the 150 MB / 5 min window.
    No 403 translation: the session URL carries its own token, a 403 there is about the session.
    The URL's query is that token (authtoken=...): an error from this call, and every exception
    chained to it, has URL queries redacted from its message before it propagates.
    """
    account = account_of(item)
    try:
        return account.transport.send(
            GraphRequest(method, url, mailbox=account.primary_smtp_address, auth=False, **kw)
        )
    except BaseException as exc:
        redact_exception(exc)
        raise


def redact_exception(exc: BaseException) -> None:
    """Rewrite, in place, the str arguments of `exc` and of its cause/context chain.

    Graph's error message (or a custom transport's) may echo the request URL; str(exc) and a
    printed traceback are built from these arguments.
    """
    seen: set[int] = set()
    stack: list[BaseException | None] = [exc]
    while stack:
        current = stack.pop()
        if current is None or id(current) in seen:
            continue
        seen.add(id(current))
        args = current.args
        redacted = tuple(redact_url_queries(a) if isinstance(a, str) else a for a in args)
        if redacted != args:
            try:
                current.args = redacted
            except (AttributeError, TypeError):  # an exception type that forbids it: leave it
                pass
        stack += [current.__cause__, current.__context__]


def list_raw(item: Any) -> Iterator[dict]:
    """Metadata of every attachment of a saved item, across pages, without contentBytes."""
    account = account_of(item)
    request = GraphRequest(
        "GET", attachments_path(item), params={"$select": LIST_SELECT}, mailbox=account.primary_smtp_address
    )
    try:
        yield from account.transport.paginate(request)
    except MissingPermission:
        raise
    except ErrorAccessDenied as exc:
        raise _missing_permission(exc, permission_for(item, READ), account) from exc


def get_json(item: Any, attachment_id: str, params: dict[str, str] | None = None) -> dict:
    """The full attachment entity (fileAttachment: with contentBytes, contentId, contentLocation).

    An itemAttachment carries its item only with params={"$expand": EXPAND_ITEM}.
    """
    response = send(item, "GET", attachment_path(item, attachment_id), permission=READ, params=params or {})
    return response.json if isinstance(response.json, dict) else {}


# The attached item with every property Graph has for it, its own attachments included (with their
# contentBytes). Graph expands two levels at most, so an item attached to an attached item comes back
# as a bare attachment entry: its `item` link points to messages('') (checked on a tenant 12.11.2026).
EXPAND_ITEM = "microsoft.graph.itemattachment/item"


def get_value(item: Any, attachment_id: str, *, what: str = "an attachment") -> GraphResponse:
    """Raw bytes of a file attachment: GET .../attachments/{id}/$value.

    For an itemAttachment Graph answers with the attached item as text: a message's MIME, an event's
    iCalendar, a contact's vCard (checked on a tenant 12.11.2026).
    Repeated when Graph cuts the body short (`_download`); IncompleteDownloadError if it keeps doing so.
    """
    path = attachment_path(item, attachment_id) + "/$value"
    return _download.fetch(lambda: send(item, "GET", path, permission=READ), what)


def delete(item: Any, attachment_id: str) -> None:
    send(item, "DELETE", attachment_path(item, attachment_id), permission=WRITE)
