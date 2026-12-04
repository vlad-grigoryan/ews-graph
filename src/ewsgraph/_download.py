"""Raw downloads (GET .../$value) that Graph cut short.

Seen on the test tenant on 04.12.2026: GET .../attachments/{id}/$value of a 10 MB file answered 200
with the file's first 1 899 916 bytes followed by a Graph error object
(`{"error":{...,"innerError":{...,"client-request-id":"..."}}}`). The status line had already gone
out, so nothing at the HTTP level shows the cut: the body simply ends with the error. The same GET
repeated a moment later came back whole.

`fetch` repeats such a GET (it is idempotent) up to ATTEMPTS times in all. A body that still ends with
an error object raises IncompleteDownloadError rather than handing back bytes that are not the file.
A file attachment then reads its contentBytes instead (FileAttachment._download): JSON that was cut
does not parse, and a real file that happens to end with such an object comes back intact that way.
"""

from __future__ import annotations

import json
import logging
import re
from collections.abc import Callable
from typing import Any

from .contracts import GraphResponse
from .errors import IncompleteDownloadError

log = logging.getLogger(__name__)

ATTEMPTS = 3
_TAIL = 64 * 1024  # a Graph error object is a few hundred bytes; look no further back than this
_ERROR_START = re.compile(rb'\{\s*"error"\s*:\s*\{')


def appended_error(body: bytes) -> dict[str, Any] | None:
    """The Graph error object `{"error": {"code": ...}}` that `body` ends with, or None."""
    if not body.endswith(b"}"):
        return None
    starts = [m.start() for m in _ERROR_START.finditer(body, max(0, len(body) - _TAIL))]
    for start in reversed(starts):  # an inner match fails to parse: the outer braces are cut off
        try:
            found = json.loads(body[start:])
        except ValueError:
            continue
        error = found.get("error") if isinstance(found, dict) else None
        if len(found) == 1 and isinstance(error, dict) and isinstance(error.get("code"), str):
            return found
    return None


def fetch(send: Callable[[], GraphResponse], what: str) -> GraphResponse:
    """`send()` the raw GET, again while Graph cuts the body short; ATTEMPTS times at most.

    A JSON answer (the transport parsed the body) is returned as is: the caller handles it.
    """
    code: object = None
    for attempt in range(1, ATTEMPTS + 1):
        response = send()
        if response.json is not None:
            return response
        error = appended_error(bytes(response.content or b""))
        if error is None:
            return response
        code = error["error"]["code"]
        log.warning("Graph cut the download of %s short and appended its error %r (attempt %d of %d)",
                    what, code, attempt, ATTEMPTS)
    raise IncompleteDownloadError(
        f"Graph cut the download of {what} short {ATTEMPTS} times in a row: each answer ended with "
        f"Graph's error {code!r} instead of the rest of the content"
    )
