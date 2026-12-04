"""ewsgraph: exchangelib-compatible API on Microsoft Graph.

Integrator-owned: streams never edit this file; the integrator adds exports after each wave.
"""

import logging as _logging

from ._planned import (
    DistributionList,
    DLMailbox,
    PostItem,
    PostReplyItem,
    Room,
    RoomList,
    discover,
)
from ._redaction import install_httpx_filter as _install_httpx_filter
from .account import Account
from .attachments import FileAttachment, ItemAttachment
from .auth import (
    Credentials,
    Identity,
    OAuth2AuthorizationCodeCredentials,
    OAuth2Credentials,
    OAuth2LegacyCredentials,
)
from .configuration import Configuration, O365InteractiveConfiguration, close_connections
from .constants import (
    BASIC,
    CBA,
    DEEP,
    DELEGATE,
    DIGEST,
    GSSAPI,
    IMPERSONATION,
    NOAUTH,
    NTLM,
    OAUTH2,
    SHALLOW,
    SSPI,
)
from .errors import *  # noqa: F403
from .extended_properties import ExtendedProperty
from .fields import (
    UTC,
    UTC_NOW,
    Attendee,
    Body,
    EWSDate,
    EWSDateTime,
    EWSTimeZone,
    HTMLBody,
    Mailbox,
)
from .folders import Folder, FolderCollection, RootOfHierarchy
from .items import (
    AcceptItem,
    CalendarItem,
    CancelCalendarItem,
    Contact,
    DeclineItem,
    Message,
    Task,
    TentativelyAcceptItem,
)
from .items._actions import ForwardItem, ReplyAllToItem, ReplyToItem
from .licensing import LicenseWarning
from .properties import UID, ItemId
from .protocol import BaseProtocol, NoVerifyHTTPAdapter, TLSClientAuth
from .query import Q
from .settings import OofSettings
from .transport import FailFast, FaultTolerance
from .version import Build, Version

__version__ = "0.1.2"

# Library logging stays silent unless the application configures logging.
_logging.getLogger(__name__).addHandler(_logging.NullHandler())
_install_httpx_filter()

__all__ = [
    "Account",
    "Attendee",
    "Body",
    "EWSDate",
    "EWSDateTime",
    "EWSTimeZone",
    "FileAttachment",
    "Folder",
    "FolderCollection",
    "HTMLBody",
    "Mailbox",
    "UTC",
    "UTC_NOW",
    "CalendarItem",
    "Configuration",
    "Credentials",
    "DELEGATE",
    "FailFast",
    "FaultTolerance",
    "IMPERSONATION",
    "ItemAttachment",
    "Message",
    "O365InteractiveConfiguration",
    "OAuth2AuthorizationCodeCredentials",
    "OAuth2Credentials",
    "OAuth2LegacyCredentials",
    "Q",
    # exchangelib auth types and Identity: accepted so exchangelib scripts import unchanged
    "BASIC",
    "CBA",
    "DIGEST",
    "GSSAPI",
    "Identity",
    "NOAUTH",
    "NTLM",
    "OAUTH2",
    "SSPI",
    # exchangelib names that work
    "AcceptItem",
    "CancelCalendarItem",
    "DeclineItem",
    "TentativelyAcceptItem",
    "Build",
    "close_connections",
    "DEEP",
    "ForwardItem",
    "ItemId",
    "ReplyAllToItem",
    "ReplyToItem",
    "RootOfHierarchy",
    "SHALLOW",
    "UID",
    "Version",
    # exchangelib names that raise an explaining error until ewsgraph supports them (_planned)
    "Contact",
    "DLMailbox",
    "ExtendedProperty",
    "LicenseWarning",
    "OofSettings",
    "Room",
    "RoomList",
    "Task",
    # exchangelib names Microsoft Graph cannot support: an explaining error or a warning
    "BaseProtocol",
    "discover",
    "DistributionList",
    "NoVerifyHTTPAdapter",
    "PostItem",
    "PostReplyItem",
    "TLSClientAuth",
]
