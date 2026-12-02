"""Fields an item reads on first access: Graph sends them only on request, or only one way at a time.

- text_body: the body as Exchange's own plain text. Graph converts the body when asked with
  ``Prefer: outlook.body-content-type="text"``; that header applies to the whole response, so the HTML
  body and the text body never come in one request.
- headers: the message's internet headers (Graph's internetMessageHeaders, sent only when selected),
  as exchangelib's MessageHeader(name, value) list, without the address headers EWS leaves out.
- received_by: the mailbox the message was delivered to. Graph has no property for it; Exchange keeps
  it in the MAPI properties PR_RECEIVED_BY_SMTP_ADDRESS (0x5D07) and PR_RECEIVED_BY_NAME (0x0040),
  read through singleValueExtendedProperties.

How they are read:

- items from a query come in groups of PREFETCH (the size of a $batch): the first read of such a field
  in a group fetches it for every item of the group in one $batch request, so a loop over 100
  messages that reads text_body sends 5 more requests, and one that never reads it sends none;
- only("headers") selects internetMessageHeaders in the query itself (it is a selectable property),
  only("text_body") and only("received_by") select nothing and read on access as above;
- an item on its own (get(), refresh(), Message(id=...)) sends one GET.

A value is kept until the item's id or changekey changes. Empty reads None, as in exchangelib. Graph
cannot filter or sort on any of them (spec/fields/*.json).
"""

from __future__ import annotations

from collections.abc import Callable, Iterable, Iterator
from typing import Any

from .._ids import path_id
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied
from ._permissions import missing_permission

PREFER_TEXT = {"Prefer": 'outlook.body-content-type="text"'}
PREFETCH = 20  # Graph's $batch limit
_CACHE = "_on_access"
_GROUP = "_on_access_group"
_PERMISSIONS = {"messages": "Mail.Read", "events": "Calendars.Read"}
RECEIVED_BY_SMTP, RECEIVED_BY_NAME = "String 0x5D07", "String 0x0040"


class OnAccess:
    """A field the item fetches on first access (see the module docstring)."""

    def __init__(
        self,
        *,
        params: dict[str, str],
        parse: Callable[[Any], Any],
        headers: dict[str, str] | None = None,
        select: tuple[str, ...] = (),
        not_settable: str | None = None,
    ):
        self.params = params  # the GET of one item that returns it
        self.headers = headers
        self.parse = parse  # Graph's item JSON -> the exchangelib value
        self.select = select  # what $select brings it with a query (only()), () when nothing does
        self.not_settable = not_settable  # why setting it is refused (exchangelib sends it; ewsgraph cannot)
        self.name = ""

    def __set_name__(self, owner: type, name: str) -> None:
        self.name = name

    def __get__(self, item: Any, owner: type | None = None) -> Any:
        if item is None:
            return self
        cached = _cached(item, self.name)
        if cached is not None:
            return cached[1]
        if not item.id or item.account is None:
            return None
        group = item.__dict__.get(_GROUP)
        if group is not None:
            group.fetch(self)
            cached = _cached(item, self.name)
            if cached is not None:
                return cached[1]
        _store(item, self.name, self._fetch_one(item))
        return _cached(item, self.name)[1]

    def __set__(self, item: Any, value: Any) -> None:
        if self.not_settable:
            from ..errors import UnsupportedFeature

            raise UnsupportedFeature(
                f"Setting {self.name} is not supported: {self.not_settable}",
                reason=self.not_settable,
                replacement="item.reply() / item.forward(), which Graph threads itself",
            )
        _store(item, self.name, value)  # read-only in exchangelib too: kept on the object, never sent

    def fill(self, item: Any, data: dict[str, Any]) -> None:
        """Take the value from a query row that selected it (only("headers"))."""
        if self.select and all(prop in data for prop in self.select):
            _store(item, self.name, self.parse(data))

    def _fetch_one(self, item: Any) -> Any:
        account = item.account
        request = GraphRequest(
            "GET",
            _path(item),
            params=dict(self.params),
            headers=dict(self.headers or {}),
            mailbox=account.primary_smtp_address,
        )
        try:
            response = account.transport.send(request)
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, _PERMISSIONS[item._ATTACHMENT_PARENT], account) from exc
        return self.parse(response.json or {})


class OnAccessGroup:
    """Items from one stretch of a query: an OnAccess field is fetched for all of them together."""

    def __init__(self, items: list[Any]):
        self.items = items
        for item in items:
            item.__dict__[_GROUP] = self

    def fetch(self, field: OnAccess) -> None:
        from .._bulk import Op, _with_query, run

        todo = [item for item in self.items if item.id and _cached(item, field.name) is None]
        if not todo:
            return
        ops = [
            Op(
                "GET",
                _with_query(_path(item), field.params),
                headers=field.headers,
                permission=_PERMISSIONS[item._ATTACHMENT_PARENT],
                done=field.parse,
            )
            for item in todo
        ]
        for item, result in zip(todo, run(todo[0].account, ops), strict=True):
            if not isinstance(result, BaseException):  # a failed one is read alone and raises then
                _store(item, field.name, result)


def fields_of(model: type) -> dict[str, OnAccess]:
    return {
        name: value
        for klass in reversed(model.__mro__)
        for name, value in vars(klass).items()
        if isinstance(value, OnAccess)
    }


def fill_from_row(item: Any, data: dict[str, Any]) -> None:
    for field in fields_of(type(item)).values():
        field.fill(item, data)


def grouped(items: Iterable[Any], size: int = PREFETCH) -> Iterator[Any]:
    """The items of an iterator, unchanged and in order, each group of `size` sharing the fetches."""
    chunk: list[Any] = []
    for item in items:
        chunk.append(item)
        if len(chunk) == size:
            yield from _group(chunk)
            chunk = []
    if chunk:
        yield from _group(chunk)


def _group(chunk: list[Any]) -> list[Any]:
    readable = [item for item in chunk if fields_of(type(item))]
    if len(readable) > 1:
        OnAccessGroup(readable)
    return chunk


def _path(item: Any) -> str:
    return f"{item.account.mailbox_path}/{item._ATTACHMENT_PARENT}/{path_id(item.id)}"


def _cached(item: Any, name: str) -> tuple[Any, Any] | None:
    cached = item.__dict__.get(_CACHE, {}).get(name)
    if cached is not None and cached[0] == (item.id, item.changekey):
        return cached
    return None


def _store(item: Any, name: str, value: Any) -> None:
    item.__dict__.setdefault(_CACHE, {})[name] = ((item.id, item.changekey), value)


# --- the fields -------------------------------------------------------------------------------------


def _text(data: Any) -> str | None:
    return ((data or {}).get("body") or {}).get("content") or None


# EWS leaves the address headers out of a message's headers (Exchange keeps them as its sender and
# recipients); Graph lists them. Without them the two lists are the same, header for header and in
# order (30 messages on the test tenant, 14.11.2026).
_ADDRESS_HEADERS = frozenset({"from", "to", "cc", "bcc", "sender"})


def _headers(data: Any) -> list[Any] | None:
    from ..properties import MessageHeader

    rows = (data or {}).get("internetMessageHeaders") or []
    return [
        MessageHeader(name=row.get("name"), value=row.get("value"))
        for row in rows
        if str(row.get("name", "")).lower() not in _ADDRESS_HEADERS
    ] or None


def _received_by(data: Any) -> Any:
    from ..fields import Mailbox

    values = {
        str(p.get("id", "")).lower(): p.get("value")
        for p in (data or {}).get("singleValueExtendedProperties") or []
    }
    address = values.get("string 0x5d07")
    if not address:
        return None
    return Mailbox(name=values.get("string 0x40") or None, email_address=address)


def _unique_body(data: Any) -> Any:
    from ..fields import Body, HTMLBody

    body = (data or {}).get("uniqueBody") or {}
    if not body.get("content"):
        return None
    return (HTMLBody if str(body.get("contentType", "")).lower() == "html" else Body)(body["content"])


def _mapi_string(tag: str, not_settable: str | None = None) -> OnAccess:
    """A message's MAPI string property read through singleValueExtendedProperties (Graph has none of
    its own): PR_IN_REPLY_TO_ID, PR_INTERNET_REFERENCES, PR_CONVERSATION_TOPIC. Same values as EWS's
    In-Reply-To, References and ConversationTopic (test tenant, 15.11.2026)."""
    graph_id = f"String {tag}"

    def parse(data: Any) -> str | None:
        from ..extended_properties import _key

        for entry in (data or {}).get("singleValueExtendedProperties") or []:
            if _key(str(entry.get("id", ""))) == _key(graph_id):
                return entry.get("value") or None
        return None

    return OnAccess(
        params={"$select": "id", "$expand": f"singleValueExtendedProperties($filter=id eq '{graph_id}')"},
        parse=parse,
        not_settable=not_settable,
    )


_THREADING = (
    "Graph keeps In-Reply-To and References for the messages it sends itself and has no property "
    "to set them on a new one"
)


class TextBodyMixin:
    text_body = OnAccess(params={"$select": "body"}, headers=PREFER_TEXT, parse=_text)


class MessageOnAccessMixin:
    headers = OnAccess(
        params={"$select": "internetMessageHeaders"}, parse=_headers, select=("internetMessageHeaders",)
    )
    received_by = OnAccess(
        params={
            "$select": "id",
            "$expand": "singleValueExtendedProperties($filter=id eq "
            f"'{RECEIVED_BY_SMTP}' or id eq '{RECEIVED_BY_NAME}')",
        },
        parse=_received_by,
    )
    # the part of the body that is new in this message of its conversation (Graph's uniqueBody;
    # Graph events have none: HTTP 400, test tenant 15.11.2026)
    unique_body = OnAccess(params={"$select": "uniqueBody"}, parse=_unique_body, select=("uniqueBody",))
    in_reply_to = _mapi_string("0x1042", _THREADING)
    references = _mapi_string("0x1039", _THREADING)
    conversation_topic = _mapi_string("0x0070")
