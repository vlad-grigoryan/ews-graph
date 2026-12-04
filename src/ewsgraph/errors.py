"""Exception hierarchy.

FROZEN CONTRACT (wave 0). Owned by the integrator; streams import from here and never edit it.
Names that exist in exchangelib keep exchangelib's names so `except exchangelib.X` code keeps
working after the import swap. Everything ewsgraph-specific derives from `EwsGraphError`.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any


class EWSError(Exception):
    """Base of every error raised by ewsgraph (same name as in exchangelib).

    ``exc.value`` is the message, as exchangelib's EWSError keeps it.
    """

    @property
    def value(self) -> Any:
        return self.__dict__.get("_value", self.args[0] if self.args else None)

    @value.setter
    def value(self, value: Any) -> None:
        self.__dict__["_value"] = value


class EwsGraphError(EWSError):
    """Base of errors that exist only in ewsgraph."""


# --- Rejected before any request is sent -------------------------------------------------------


class UnsupportedFeature(EwsGraphError):
    """A call that Graph cannot express. Always carries the reason and, if one exists, a replacement.

    Raised before any HTTP request, never as a silent fallback.
    """

    def __init__(self, message: str, *, reason: str = "", replacement: str | None = None):
        self.reason = reason or message
        self.replacement = replacement
        text = message
        if replacement:
            text = f"{message} Use instead: {replacement}"
        super().__init__(text)


class UnsupportedField(UnsupportedFeature):
    """An exchangelib field ewsgraph cannot provide (instead of a silent None).

    graph_property=None: Graph has no equivalent. graph_property="parentFolderId": Graph has one,
    but ewsgraph does not map it yet; the message must not claim that Graph lacks it.
    """

    def __init__(
        self,
        model: str,
        field: str,
        *,
        reason: str = "",
        replacement: str | None = None,
        graph_property: str | None = None,
    ):
        self.model = model
        self.field = field
        self.graph_property = graph_property
        if graph_property:
            message = (
                f"{model}.{field} (Graph: {graph_property}) is not supported by this ewsgraph "
                "version yet."
            )
        else:
            message = f"{model}.{field} has no Microsoft Graph equivalent."
        super().__init__(message, reason=reason, replacement=replacement)


class UnsupportedQuery(UnsupportedFeature):
    """A QuerySet expression that Graph OData cannot express."""


class UnsupportedCredentials(UnsupportedFeature):
    """Credentials Graph cannot use, e.g. username/password basic auth."""


class InvalidField(EwsGraphError, ValueError):
    """Unknown field name (a typo, not a Graph limitation). exchangelib raises ValueError here."""


class InvalidQuery(EwsGraphError, ValueError):
    """Malformed query arguments, e.g. a negative slice step or an unknown lookup."""


class UnconfirmedAttachmentError(EwsGraphError):
    """A draft has attachments whose upload had no definite outcome; ewsgraph refuses to send it.

    `attachments` are the names, `item_id` the draft. Resolve by detach() (drop it) or attach() again
    (may create a duplicate if the first upload did complete).
    """

    def __init__(self, attachments: tuple[str, ...], item_id: str | None):
        self.attachments = tuple(attachments)
        self.item_id = item_id
        names = ", ".join(repr(n) for n in self.attachments)
        super().__init__(
            f"Attachment(s) {names} on draft {item_id} may or may not have been uploaded: the last "
            "request had no definite answer. ewsgraph will not send this draft until you resolve it: "
            "detach() the attachment, or attach() it again (this may create a duplicate)."
        )


# --- QuerySet results (exchangelib names) ------------------------------------------------------


class DoesNotExist(EWSError):
    """QuerySet.get() found nothing."""


class MultipleObjectsReturned(EWSError):
    """QuerySet.get() found more than one item."""


# --- Raised after a request --------------------------------------------------------------------


class TransportError(EWSError):
    """Network-level failure or an HTTP error from Graph (same name as in exchangelib).

    `outcome_unknown` is True when Graph may already have acted on the request (a non-idempotent
    request that timed out, lost its connection, or got a 5xx/408). The transport never retries such a
    request; callers must not blindly repeat it either (a repeated sendMail can send a mail twice).
    """

    outcome_unknown: bool = False


class IncompleteDownloadError(TransportError):
    """Graph answered 200 to a raw download (GET .../$value) but cut the content short and ended it
    with its own error object, on every attempt. ewsgraph-only: EWS has no such failure."""


class ResponseMessageError(TransportError):
    """An error answer from the server (exchangelib's base of every EWS response code)."""


# --- Recurring series (exchangelib names; raised by master.occurrence(index) when it is resolved) --


class ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange(ResponseMessageError):
    """The series has fewer occurrences than the index, or the item is not a series master."""


class ErrorCalendarOccurrenceIsDeletedFromRecurrence(ResponseMessageError):
    """The occurrence at that index was deleted from the series."""


# --- Free/busy (exchangelib name; stands in place of one mailbox in get_free_busy_info()) ------------


class ErrorMailRecipientNotFound(ResponseMessageError):
    """The address has no mailbox in the directory (Graph's getSchedule responseCode 5009)."""


class GraphHTTPError(ResponseMessageError):
    """Graph returned a non-2xx status. Subclasses below map the common statuses."""

    def __init__(
        self,
        message: str,
        *,
        status: int,
        code: str | None = None,
        request_id: str | None = None,
        headers: Mapping[str, str] | None = None,
        body: Any = None,
    ):
        self.status = status
        self.code = code
        self.request_id = request_id
        self.headers = dict(headers or {})
        self.body = body
        super().__init__(message)


class UnauthorizedError(GraphHTTPError):
    """401: token missing, expired or for the wrong audience."""


class AuthenticationError(UnauthorizedError):
    """Entra ID refused to issue a token, or no usable token is left.

    Subclass of UnauthorizedError (and so of TransportError and EWSError), the class exchangelib
    raises for invalid credentials, so `except UnauthorizedError` keeps working.
    `status` is 401 by convention: no request was authorised. `code` is the OAuth error
    ("invalid_client") or an ewsgraph code ("token_expired", "token_rejected", "invalid_tenant").
    `request_id` is Entra's Trace ID, which the sign-in logs call "Request ID".
    """

    def __init__(
        self,
        message: str,
        *,
        code: str,
        hint: str = "",
        aadsts: int | None = None,
        description: str = "",
        correlation_id: str | None = None,
        trace_id: str | None = None,
        body: Any = None,
    ):
        self.hint = hint
        self.aadsts = aadsts
        self.description = description
        self.correlation_id = correlation_id
        self.trace_id = trace_id
        super().__init__(message, status=401, code=code, request_id=trace_id, body=body)


class ErrorAccessDenied(GraphHTTPError):
    """403: the app lacks a permission or the mailbox is outside its RBAC scope."""


class MissingPermission(ErrorAccessDenied):
    """403 where ewsgraph knows which permission is missing (`hint` says what to grant)."""

    def __init__(self, message: str, *, required: tuple[str, ...] = (), hint: str = "", **kw: Any):
        self.required = tuple(required)
        self.hint = hint
        super().__init__(message, **kw)


class ErrorItemNotFound(GraphHTTPError):
    """404 on an item."""


class ErrorFolderNotFound(ErrorItemNotFound):
    """404 on a folder."""


class ErrorFolderExists(GraphHTTPError):
    """409: a folder with this name already exists in the parent folder (exchangelib name)."""


class ErrorInvalidRequest(GraphHTTPError):
    """400: Graph rejected the request (bad filter, bad body)."""


class ErrorServerBusy(GraphHTTPError):
    """429 or 503 with Retry-After. `back_off` is the wait in seconds Graph asked for (or None)."""

    def __init__(self, message: str, *, back_off: float | None = None, **kw: Any):
        self.back_off = back_off
        super().__init__(message, **kw)


class ErrorTimeoutExpired(GraphHTTPError):
    """504 from Graph (often a large page without $select)."""


class ErrorInternalServerError(GraphHTTPError):
    """Other 5xx."""


class RateLimitError(TransportError):
    """Retries gave up: the total wait would exceed the retry policy's max_wait (exchangelib name)."""

    def __init__(self, message: str, *, wait: float | None = None, last_error: Exception | None = None):
        self.wait = wait
        self.last_error = last_error
        super().__init__(message)


_STATUS_MAP: dict[int, type[GraphHTTPError]] = {
    400: ErrorInvalidRequest,
    401: UnauthorizedError,
    403: ErrorAccessDenied,
    404: ErrorItemNotFound,
    429: ErrorServerBusy,
    503: ErrorServerBusy,
    504: ErrorTimeoutExpired,
}


def _add_exchangelib_names() -> None:
    """Every other exception name of exchangelib, under its exchangelib base (_exchangelib_errors)."""
    import builtins

    from ._exchangelib_errors import OTHER_ERRORS, RESPONSE_MESSAGE_ERRORS

    names = globals()
    todo = dict(OTHER_ERRORS) | {n: "ResponseMessageError" for n in RESPONSE_MESSAGE_ERRORS}
    while todo:
        for name, base in list(todo.items()):
            if name in names:
                del todo[name]
            elif base in names or hasattr(builtins, base):
                parent = names.get(base) or getattr(builtins, base)
                doc = f"exchangelib's {name}. ewsgraph raises it only where Graph's answer means the same."
                names[name] = type(name, (parent,), {"__doc__": doc, "__module__": __name__})
                del todo[name]


_add_exchangelib_names()


def parse_retry_after(headers: Mapping[str, str]) -> float | None:
    """Retry-After in seconds, or None. Only the delta-seconds form is used by Graph."""
    for key, value in headers.items():
        if key.lower() == "retry-after":
            try:
                return max(0.0, float(value))
            except (TypeError, ValueError):
                return None
    return None


def mark_outcome_unknown(exc: TransportError, note: str = "") -> TransportError:
    """Flag `exc` as "Graph may already have processed this request" and append `note` to its text."""
    exc.outcome_unknown = True
    note = note or "Graph may already have processed this request; do not repeat it blindly."
    if exc.args and isinstance(exc.args[0], str):
        if note not in exc.args[0]:
            exc.args = (f"{exc.args[0]} ({note})",) + exc.args[1:]
    else:
        exc.args = (note,)
    return exc


def from_response(status: int, headers: Mapping[str, str], body: Any) -> GraphHTTPError:
    """Build the exception for a non-2xx Graph response.

    `body` is the parsed JSON (Graph sends {"error": {"code", "message", "innerError"}}) or raw text.
    The transport decides whether to retry; this function only classifies.
    """
    code = None
    message = f"Graph returned HTTP {status}"
    request_id = None
    if isinstance(body, dict) and isinstance(body.get("error"), dict):
        err = body["error"]
        code = err.get("code")
        if err.get("message"):
            message = f"{message}: {err['message']}"
        inner = err.get("innerError") or err.get("innererror") or {}
        if isinstance(inner, dict):
            request_id = inner.get("request-id") or inner.get("requestId")
    for key, value in headers.items():
        if key.lower() == "request-id" and not request_id:
            request_id = value
    if code:
        message = f"{message} ({code})"
    # Graph sometimes echoes a URL (nextLink, upload URL) in its message; its query may carry a
    # credential or e-mail addresses. The raw body stays available as `exc.body` (data, not text).
    from ._redaction import redact_url_queries

    message = redact_url_queries(message)

    cls = _STATUS_MAP.get(status)
    if cls is None:
        cls = ErrorInternalServerError if status >= 500 else GraphHTTPError
    cls = _with_code(cls, code)
    kw: dict[str, Any] = dict(status=status, code=code, request_id=request_id, headers=headers, body=body)
    if issubclass(cls, ErrorServerBusy):
        return cls(message, back_off=parse_retry_after(headers), **kw)
    return cls(message, **kw)


_COMBINED: dict[tuple[type, type], type] = {}


def _with_code(cls: type[GraphHTTPError], code: str | None) -> type[GraphHTTPError]:
    """Graph's mail errors often carry the EWS response code ("ErrorInvalidIdMalformed",
    "ErrorQuotaExceeded"...): the error is then also exchangelib's class of that name, so both
    ``except ErrorInvalidRequest`` and ``except ErrorInvalidIdMalformed`` catch it."""
    named = globals().get(code) if code else None
    if not isinstance(named, type) or not issubclass(named, ResponseMessageError) or issubclass(cls, named):
        return cls
    if issubclass(named, cls):
        return named
    key = (cls, named)
    if key not in _COMBINED:
        namespace = {"__doc__": named.__doc__, "__module__": __name__}
        _COMBINED[key] = type(named.__name__, (cls, named), namespace)
    return _COMBINED[key]
