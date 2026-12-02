"""Keeping URL query strings out of logs and tracebacks. Integrator-owned.

Upload-session URLs carry a bearer-like `authtoken` in the query, and Graph query strings carry e-mail
addresses in $filter. Scope of the guarantee: ewsgraph's own log lines and exceptions, and the records of
the "httpx" logger (which logs every request URL at INFO). Not claimed: what application handlers or
other libraries log.
"""

from __future__ import annotations

import logging
import re

# Single quotes are legal in URLs (Users('x')), so only whitespace, '"', '<', '>' end one.
_URL_QUERY = re.compile(r"(?P<base>\bhttps?://[^\s?#\"<>]+)\?[^\s#\"<>]*")
REDACTED = "<redacted>"


def redact_url_queries(text: str) -> str:
    """Replace the query string of every http(s) URL in `text` with "?<redacted>"."""
    return _URL_QUERY.sub(lambda m: f"{m.group('base')}?{REDACTED}", text)


class QueryRedactingFilter(logging.Filter):
    """Rewrites the formatted record (httpx passes the URL as a %-argument)."""

    def filter(self, record: logging.LogRecord) -> bool:
        try:
            message = record.getMessage()
        except Exception:  # a malformed record is not ours to fix
            return True
        redacted = redact_url_queries(message)
        if redacted != message:
            record.msg, record.args = redacted, None
        return True


def install_httpx_filter() -> None:
    """Idempotent: attach the filter to the "httpx" logger once per process."""
    logger = logging.getLogger("httpx")
    if not any(isinstance(f, QueryRedactingFilter) for f in logger.filters):
        logger.addFilter(QueryRedactingFilter())


class SanitizedCause(Exception):
    """Stands in for an httpx exception in an exception chain, with URL queries redacted."""

    def __init__(self, original: BaseException):
        self.original_type = type(original).__name__
        super().__init__(f"{self.original_type}: {redact_url_queries(str(original))}")
