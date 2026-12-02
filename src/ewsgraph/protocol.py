"""exchangelib.protocol names, so `from ewsgraph.protocol import BaseProtocol, NoVerifyHTTPAdapter` works.

These settings tune the HTTP connection to an Exchange server. ewsgraph talks only to
graph.microsoft.com through httpx, so:

- `BaseProtocol.HTTP_ADAPTER_CLS = NoVerifyHTTPAdapter` (turns off certificate checks for on-premises
  servers with self-signed certificates) is ignored with a warning. Graph's certificate is always
  verified;
- any other `BaseProtocol.X = ...` setting is also ignored with a warning;
- `BaseProtocol.HTTP_ADAPTER_CLS = TLSClientAuth` (client-certificate sign-in to on-premises
  Exchange) raises UnsupportedCredentials: Graph signs in only through Entra ID.
"""

from __future__ import annotations

import warnings
from typing import Any

from ._planned import NEVER, refusal
from ._planned import AccountProtocol as Protocol  # exchangelib's class of account.protocol
from .configuration import close_connections
from .errors import UnsupportedCredentials
from .transport import FailFast, FaultTolerance

__all__ = ["BaseProtocol", "FailFast", "FaultTolerance", "NoVerifyHTTPAdapter", "Protocol", "TLSClientAuth",
           "close_connections"]

_TLS_REASON = (
    "client-certificate TLS sign-in is for on-premises Exchange; Microsoft Graph signs in only through "
    "Entra ID."
)
_TLS_REPLACEMENT = (
    "OAuth2Credentials(client_id, tenant_id=..., certificate={'private_key': ..., 'thumbprint': ...}) "
    "for app-only sign-in with a certificate"
)


class NoVerifyHTTPAdapter:
    """exchangelib's adapter that skips certificate checks. ewsgraph never skips them."""


class TLSClientAuth:
    """exchangelib's client-certificate adapter. Refused when set on BaseProtocol or created."""

    cert_file: str | None = None

    def __init__(self, *args: Any, **kwargs: Any):
        raise refusal("TLSClientAuth", NEVER, _TLS_REASON, _TLS_REPLACEMENT, UnsupportedCredentials)


class _IgnoredSettings(type):
    def __setattr__(cls, name: str, value: Any) -> None:
        if name == "HTTP_ADAPTER_CLS" and isinstance(value, type) and issubclass(value, TLSClientAuth):
            raise refusal(
                "BaseProtocol.HTTP_ADAPTER_CLS = TLSClientAuth", NEVER, _TLS_REASON, _TLS_REPLACEMENT,
                UnsupportedCredentials,
            )
        if name == "HTTP_ADAPTER_CLS" and value is NoVerifyHTTPAdapter:
            note = "Graph's certificate is always verified."
        else:
            note = "ewsgraph connects only to graph.microsoft.com through its own HTTP client."
        warnings.warn(f"BaseProtocol.{name} is ignored: {note}", stacklevel=2)
        super().__setattr__(name, value)


class BaseProtocol(metaclass=_IgnoredSettings):
    """exchangelib's connection settings class. Settings on it are accepted and ignored."""

    HTTP_ADAPTER_CLS: Any = None
    USERAGENT: str | None = None
    TIMEOUT: int | None = None
    SESSION_POOLSIZE: int | None = None

