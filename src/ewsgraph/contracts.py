"""Interfaces between the streams.

FROZEN CONTRACT (wave 0). Owned by the integrator. A stream that needs a change here writes the
proposal into its final report instead of editing this file.

Who implements what:
- TokenProvider .......... ewsgraph.auth       (C1)   credential classes
- Transport .............. ewsgraph.transport  (C2)   HttpTransport(BaseTransport)
- QuerySet / Q ........... ewsgraph.query      (C3)   consumes QuerySource + ItemModel + FieldSpec
- FieldSpec, ItemModel ... ewsgraph.fields / ewsgraph.items (C4)
- QuerySource ............ ewsgraph.folders    (integrator now, D1 later)
"""

from __future__ import annotations

from collections.abc import Iterable, Iterator, Mapping
from dataclasses import dataclass, field
from typing import Any, ClassVar, Protocol, runtime_checkable

GRAPH_V1 = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = "https://graph.microsoft.com/.default"
MAX_CONCURRENT_PER_MAILBOX = 4  # Outlook limit; Configuration clamps max_connections to this


# --- Auth (C1) ---------------------------------------------------------------------------------


@runtime_checkable
class TokenProvider(Protocol):
    """Anything that yields a Graph bearer token. Every credential class implements this."""

    client_id: str | None
    tenant_id: str | None

    def get_token(self, force_refresh: bool = False, rejected_token: str | None = None) -> str:
        """Return a valid access token for GRAPH_SCOPE (cached until shortly before expiry).

        After a 401 the transport calls get_token(force_refresh=True, rejected_token=<the token
        Graph refused>). The provider fetches a new token only if its cached token equals
        rejected_token; otherwise another caller already refreshed, and the cached token is
        returned. So a burst of 401s on one old token costs one fetch, and a freshly issued token
        that is itself rejected still triggers a new fetch.
        force_refresh=True with rejected_token=None always bypasses the cache.
        A rejected_token is never returned again, whatever force_refresh says.
        `rejected_token` is optional for compatibility: the transport passes it only to providers
        whose get_token accepts it, else it calls get_token(force_refresh=True).
        """
        ...


# --- Transport (C2) ----------------------------------------------------------------------------


@dataclass(frozen=True)
class GraphRequest:
    """One Graph call, independent of the HTTP library.

    path: relative to the Graph v1.0 root ("/users/a@b.com/messages"), or an absolute https URL
          (an @odata.nextLink or an upload-session URL). With an absolute URL, `params` must be
          empty: the URL already carries them and is used verbatim, never re-parsed.
    mailbox: SMTP address the call is about. Drives the per-mailbox limits (4 concurrent,
          10 000 per 10 min, 150 MB upload per 5 min). None for tenant-level calls.
    auth: False for pre-authenticated upload-session URLs, which reject an Authorization header.
    idempotent: None (the default) decides by the method; True marks a POST that only reads, such as
          a $batch of GETs, so a transport may retry it as it retries a GET.
    """

    method: str
    path: str
    params: Mapping[str, str] = field(default_factory=dict)
    json: Any = None
    content: bytes | None = None
    headers: Mapping[str, str] = field(default_factory=dict)
    mailbox: str | None = None
    auth: bool = True
    idempotent: bool | None = None


@dataclass
class GraphResponse:
    status: int
    headers: Mapping[str, str] = field(default_factory=dict)
    json: Any = None  # parsed body when the response is JSON, else None
    content: bytes = b""


@runtime_checkable
class Transport(Protocol):
    def send(self, request: GraphRequest) -> GraphResponse:
        """Perform the call. Returns only 2xx responses.

        Non-2xx raises the exception from `ewsgraph.errors.from_response`, after whatever retries
        the implementation's retry policy allows. RateLimitError when the policy gives up.

        Rule for every implementation (wave-2 fix review): a non-idempotent request (POST) is never
        retried after an outcome that leaves it unknown whether Graph acted (timeout or connection
        loss after sending, 408, 5xx); it is raised at once with `outcome_unknown = True`
        (errors.mark_outcome_unknown). Only 429 (and one token refresh after a 401) may be retried
        for every method.
        """
        ...

    def paginate(self, request: GraphRequest, *, limit: int | None = None) -> Iterator[dict]:
        """Yield items from `value` across pages, following @odata.nextLink verbatim."""
        ...


class BaseTransport:
    """Shared paging logic. Implementations subclass this and implement `send` only."""

    def send(self, request: GraphRequest) -> GraphResponse:  # pragma: no cover - abstract
        raise NotImplementedError

    def paginate(self, request: GraphRequest, *, limit: int | None = None) -> Iterator[dict]:
        if limit is not None and limit <= 0:
            return
        yielded = 0
        response = self.send(request)
        while True:
            body = response.json or {}
            for item in body.get("value", []):
                yield item
                yielded += 1
                if limit is not None and yielded >= limit:
                    return
            next_link = body.get("@odata.nextLink")
            if not next_link:
                return
            response = self.send(
                GraphRequest(
                    "GET",
                    next_link,
                    headers=request.headers,
                    mailbox=request.mailbox,
                    auth=request.auth,
                )
            )


# --- Fields and item models (C4) ---------------------------------------------------------------


class FieldSpec(Protocol):
    """How one exchangelib field maps to Graph. Loaded from spec/fields/<model>.json."""

    name: str  # exchangelib attribute, e.g. "datetime_received"
    graph_property: str  # top-level Graph property for $select, e.g. "receivedDateTime"
    # OData path for $filter/$orderby, e.g. "from/emailAddress/address"; None = not filterable
    filter_path: str | None
    sortable: bool
    read_only: bool
    # OData literal usable as a semantics-preserving lower bound when this field is sorted under a
    # $filter without its own condition (Graph's InefficientFilter rule), e.g. "1601-01-01T00:00:00Z"
    # for never-null datetimes (FILETIME floor). None = no such bound; the sort is rejected.
    # This is an ASSUMPTION to be confirmed on a tenant before v0.1 (see OWNERSHIP.md).
    order_floor: str | None
    # Optional: the value kind ("str", "mailbox", "strings", "body", "bool", "datetime", ...). The query
    # compiler uses it for text lookups and list fields; a spec without it is read by its value.
    # kind: str

    def to_odata(self, value: Any) -> str:
        """Python value -> OData literal ("true", "'it''s'", "2026-01-01T00:00:00Z").

        Raises InvalidQuery for a value of the wrong type.
        """
        ...

    def from_graph(self, item: Mapping[str, Any]) -> Any:
        """Read this field's Python value from a Graph item JSON object (missing -> field default)."""
        ...

    def to_graph(self, value: Any) -> dict[str, Any]:
        """Graph JSON fragment for create/PATCH, e.g. {"isRead": True}."""
        ...


class ItemModel(Protocol):
    """Class-level interface of Message / CalendarItem as seen by the query compiler and folders."""

    MODEL_NAME: ClassVar[str]  # "Message"

    id: str | None  # in EWS's form outside, Graph's in requests (ewsgraph._ids)
    changekey: str | None

    @classmethod
    def get_field(cls, name: str) -> FieldSpec:
        """InvalidField for an unknown name; UnsupportedField for a known one without Graph equivalent."""
        ...

    @classmethod
    def default_select(cls) -> tuple[str, ...]:
        """Graph properties for $select when the caller did not use .only()."""
        ...

    @classmethod
    def from_graph(cls, data: Mapping[str, Any], *, account: Any = None, folder: Any = None) -> Any: ...

    def to_graph(self, fields: Iterable[str] | None = None) -> dict[str, Any]: ...


# --- Query source (folders) --------------------------------------------------------------------


class QuerySource(Protocol):
    """What a QuerySet runs against: a folder, a calendar view, ..."""

    account: Any
    transport: Transport
    mailbox: str  # SMTP address
    collection_path: str  # "/users/a@b.com/mailFolders/inbox/messages"
    item_model: type[ItemModel]
    base_params: Mapping[str, str]  # always sent, e.g. calendarView start/end; usually empty
