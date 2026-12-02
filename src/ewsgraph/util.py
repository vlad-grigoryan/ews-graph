"""The part of exchangelib.util that scripts use outside exchangelib.

exchangelib.util is mostly EWS XML helpers, which have no use on Microsoft Graph. Scripts import it
for PrettyXmlHandler, a logging handler that pretty-prints the EWS XML exchangelib logs. ewsgraph
sends JSON, so the handler here writes log records as they are. Setting an attribute on the module
(``exchangelib.util.DEFAULT_TIMEZONE = ...``) works and has no effect.
"""

from __future__ import annotations

import logging

__all__ = ["PrettyXmlHandler"]


class PrettyXmlHandler(logging.StreamHandler):
    """exchangelib's handler for its XML log records; writes ewsgraph's records unchanged."""
