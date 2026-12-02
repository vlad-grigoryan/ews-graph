"""Credentials (stream C1).

Required exports (contract): Credentials, OAuth2Credentials, OAuth2AuthorizationCodeCredentials.
Every credential class implements ewsgraph.contracts.TokenProvider.

- Credentials(username, password): raises UnsupportedCredentials (basic auth is off in Exchange Online).
- OAuth2Credentials: app-only tokens through MSAL with a client secret or (keyword `certificate`) a
  certificate, or a supplied access_token used until it expires.
- OAuth2AuthorizationCodeCredentials, OAuth2LegacyCredentials, O365InteractiveCredentials: signed in
  as a user (delegated permissions), see ewsgraph.auth.delegated.
- AuthenticationError: Entra ID refused a token. Defined in ewsgraph.errors (a subclass of
  UnauthorizedError) and re-exported here.
- Identity: exchangelib's mailbox identity for OAuth2Credentials; kept, not needed by Graph.
- token_claims(token): unverified roles/tid/aud/exp of a JWT, for `ewsgraph doctor`.
"""

from __future__ import annotations

from ..errors import AuthenticationError
from .credentials import BaseCredentials, BaseOAuth2Credentials, Credentials, OAuth2Credentials
from .delegated import (
    O365InteractiveCredentials,
    OAuth2AuthorizationCodeCredentials,
    OAuth2LegacyCredentials,
)
from .identity import Identity
from .jwt import decode_payload, token_claims
from .token_errors import error_from_msal

__all__ = [
    "AuthenticationError",
    "BaseCredentials",
    "BaseOAuth2Credentials",
    "Credentials",
    "Identity",
    "O365InteractiveCredentials",
    "OAuth2AuthorizationCodeCredentials",
    "OAuth2Credentials",
    "OAuth2LegacyCredentials",
    "decode_payload",
    "error_from_msal",
    "token_claims",
]
