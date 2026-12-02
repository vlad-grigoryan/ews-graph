"""HTTP transport for Microsoft Graph (stream C2).

Required exports (contract):
  HttpTransport(token_provider, *, retry_policy=None, max_connections=4, base_url=GRAPH_V1,
                http_client=None, ...)  -> subclass of ewsgraph.contracts.BaseTransport
  FaultTolerance(max_wait=3600), FailFast()   (exchangelib names for retry policies)

Also exported: RetryPolicy (exchangelib's base-class name), MailboxLimits / MailboxLimiter
(per-mailbox budgets), LimiterRegistry / SHARED_LIMITERS (limiters shared per app + mailbox across
the process, see ``limits``), DEFAULT_MAX_WAIT (budget of the default policy).
"""

from __future__ import annotations

from .http import HttpTransport
from .limits import SHARED_LIMITERS, LimiterRegistry, MailboxLimiter, MailboxLimits
from .retry import DEFAULT_MAX_WAIT, FailFast, FaultTolerance, RetryPolicy

__all__ = [
    "DEFAULT_MAX_WAIT",
    "FailFast",
    "FaultTolerance",
    "SHARED_LIMITERS",
    "HttpTransport",
    "LimiterRegistry",
    "MailboxLimiter",
    "MailboxLimits",
    "RetryPolicy",
]
