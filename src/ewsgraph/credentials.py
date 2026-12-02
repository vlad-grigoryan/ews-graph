"""exchangelib.credentials names: ``from ewsgraph.credentials import OAuth2Credentials`` works.

The classes live in ewsgraph.auth; see there what each one does on Microsoft Graph.
"""

from __future__ import annotations

from .auth import (
    BaseCredentials,
    BaseOAuth2Credentials,
    Credentials,
    Identity,
    O365InteractiveCredentials,
    OAuth2AuthorizationCodeCredentials,
    OAuth2Credentials,
    OAuth2LegacyCredentials,
)
from .constants import DELEGATE, IMPERSONATION

ACCESS_TYPES = (IMPERSONATION, DELEGATE)

__all__ = [
    "ACCESS_TYPES",
    "BaseCredentials",
    "BaseOAuth2Credentials",
    "Credentials",
    "DELEGATE",
    "IMPERSONATION",
    "Identity",
    "O365InteractiveCredentials",
    "OAuth2AuthorizationCodeCredentials",
    "OAuth2Credentials",
    "OAuth2LegacyCredentials",
]
