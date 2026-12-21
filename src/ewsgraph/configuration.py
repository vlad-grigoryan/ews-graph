"""exchangelib-compatible Configuration. Wave 0, integrator-owned."""

from __future__ import annotations

import threading
import warnings
import weakref
from typing import Any

from .contracts import MAX_CONCURRENT_PER_MAILBOX, Transport
from .version import Version as Version

# Configurations whose HTTP transport ewsgraph created (not one passed in), for close_connections().
_OPEN: weakref.WeakSet[Configuration] = weakref.WeakSet()
_OPEN_LOCK = threading.Lock()


def close_connections() -> None:
    """exchangelib's close_connections(): close the HTTP connections ewsgraph opened.

    A Configuration used again afterwards opens a new connection pool. Transports passed in with
    Configuration(transport=...) belong to the caller and are left open.
    """
    with _OPEN_LOCK:
        configs = list(_OPEN)
        _OPEN.clear()
    for config in configs:
        transport, config._transport = config._transport, None
        if transport is not None:
            transport.close()


def _close_own(config: Configuration) -> None:
    """account.protocol.close(): close the connections this configuration opened; the next request
    opens new ones. A transport passed in with Configuration(transport=...) is the caller's."""
    with _OPEN_LOCK:
        owned = config in _OPEN
        _OPEN.discard(config)
    if owned:
        transport, config._transport = config._transport, None
        if transport is not None:
            transport.close()


class Configuration:
    """Same signature as exchangelib.Configuration.

    `server`, `service_endpoint`, `auth_type` and `version` are accepted and ignored: Graph has one
    endpoint and one auth scheme. `transport` is an ewsgraph extension for tests and custom stacks.
    """

    def __init__(
        self,
        credentials: Any = None,
        server: str | None = None,
        service_endpoint: str | None = None,
        auth_type: Any = None,
        version: Any = None,
        retry_policy: Any = None,
        max_connections: int | None = None,
        *,
        transport: Transport | None = None,
    ):
        self.credentials = credentials
        self.server = server
        self.service_endpoint = service_endpoint
        self.auth_type = auth_type
        self.version = version
        self.retry_policy = retry_policy
        if max_connections is not None and max_connections > MAX_CONCURRENT_PER_MAILBOX:
            warnings.warn(
                f"max_connections={max_connections} lowered to {MAX_CONCURRENT_PER_MAILBOX}: "
                "Graph allows 4 concurrent requests per mailbox.",
                stacklevel=2,
            )
            max_connections = MAX_CONCURRENT_PER_MAILBOX
        self.max_connections = max_connections or MAX_CONCURRENT_PER_MAILBOX
        self._transport = transport

    @property
    def transport(self) -> Transport:
        if self._transport is None:
            if self.credentials is None:
                raise ValueError("Configuration needs credentials (or an explicit transport)")
            from .transport import HttpTransport  # C2

            self._transport = HttpTransport(
                self.credentials,
                retry_policy=self.retry_policy,
                max_connections=self.max_connections,
            )
            with _OPEN_LOCK:
                _OPEN.add(self)
        return self._transport


class O365InteractiveConfiguration(Configuration):
    """exchangelib's O365InteractiveConfiguration(client_id, username): a browser window opens to sign
    the user in (ewsgraph.auth.delegated.O365InteractiveCredentials), then ewsgraph works as that user::

        config = O365InteractiveConfiguration(client_id, "user@contoso.com", tenant_id="contoso.com")
        account = Account("user@contoso.com", config=config, access_type=DELEGATE)

    tenant_id (keyword) is an ewsgraph extension, needed for a single-tenant app registration.
    """

    SERVER = "outlook.office365.com"

    def __init__(self, client_id: str, username: str, *, tenant_id: str | None = None):
        from .auth.delegated import O365InteractiveCredentials
        from .constants import OAUTH2

        credentials = O365InteractiveCredentials(client_id=client_id, username=username, tenant_id=tenant_id)
        super().__init__(server=self.SERVER, auth_type=OAUTH2, credentials=credentials)
