"""exchangelib names that ewsgraph accepts but cannot run yet, or cannot run on Microsoft Graph at all.

An exchangelib script often imports more names than it uses. A missing name fails the whole script
at import, even when that code path never runs. So every exchangelib name can be imported. Using
one of these raises UnsupportedFeature (or UnsupportedCredentials for sign-in), before any request,
with three things in the message:

- when it arrives ("arrives in ewsgraph v0.2", "is planned for a later ewsgraph version") or why
  it never can ("cannot work with Microsoft Graph");
- what Graph has, or lacks, behind it;
- what to use instead, where something exists.
"""

from __future__ import annotations

from typing import Any

from .errors import UnsupportedFeature

V02 = "arrives in ewsgraph v0.2"
LATER = "is planned for a later ewsgraph version"
NEVER = "cannot work with Microsoft Graph"


def refusal(
    name: str, when: str, reason: str, replacement: str | None = None, error: type = UnsupportedFeature
) -> UnsupportedFeature:
    return error(f"{name} {when}: {reason}", reason=reason, replacement=replacement)


class _Refused:
    """Base of the placeholder classes: creating one raises the explaining error."""

    _WHEN = V02
    _REASON = ""
    _REPLACEMENT: str | None = None
    _ERROR: type = UnsupportedFeature

    def __init__(self, *args: Any, **kwargs: Any):
        raise refusal(type(self).__name__, self._WHEN, self._REASON, self._REPLACEMENT, self._ERROR)


# --- planned later ------------------------------------------------------------------------------

from dataclasses import dataclass  # noqa: E402

from .fields import Mailbox  # noqa: E402


@dataclass
class Room(Mailbox):
    """exchangelib's Room: a room mailbox from account.protocol.get_rooms() (Graph /places)."""


@dataclass
class RoomList(Mailbox):
    """exchangelib's RoomList: a room list from account.protocol.get_roomlists() (Graph /places)."""

    mailbox_type: str = "PublicDL"


@dataclass
class DLMailbox(Mailbox):
    """exchangelib's DLMailbox: a distribution list to expand with account.protocol.expand_dl()."""


class Persona(_Refused):
    _WHEN = LATER
    _REASON = "people search (exchangelib's FindPeople and GetPersona) maps to Graph's /people."


# --- cannot work with Microsoft Graph -------------------------------------------------------------

_PUBLIC_FOLDERS = (
    "post items live in public folders, and Microsoft Graph has no public folder API "
    "(Microsoft has said it will not add one)."
)


class PostItem(_Refused):
    _WHEN = NEVER
    _REASON = _PUBLIC_FOLDERS


class PostReplyItem(_Refused):
    _WHEN = NEVER
    _REASON = _PUBLIC_FOLDERS


class DistributionList(_Refused):
    _WHEN = NEVER
    _REASON = "Microsoft Graph has no API for Outlook contact groups (personal distribution lists)."
    _REPLACEMENT = "a distribution group or Microsoft 365 group, read through Graph's /groups"


def discover(email: str, *args: Any, **kwargs: Any) -> Any:
    raise refusal(
        "discover()",
        "is not needed",
        "autodiscover finds a mailbox's EWS server, and Microsoft Graph has one endpoint, "
        "graph.microsoft.com, for every mailbox.",
        "Account(primary_smtp_address, credentials=..., autodiscover=False)",
    )


class AccountProtocol:
    """account.protocol: exchangelib's Protocol methods. get_free_busy_info() (Graph's getSchedule),
    get_roomlists() and get_rooms() (Graph's /places) work; the others are refused with the reason."""

    _METHODS = {
        "convert_ids": (
            LATER,
            "EWS ids are converted with Graph's /translateExchangeIds.",
        ),
    }

    def __init__(self, account: Any):
        self.account = account

    def resolve_names(self, names: Any, parent_folders: Any = None, return_full_contact_data: bool = False,
                      search_scope: Any = None, shape: Any = None) -> list[Any]:
        """exchangelib's protocol.resolve_names(): Mailbox objects (or (Mailbox, Contact) pairs) for each
        name, from Graph's /users, /groups and the mailbox's contacts; ErrorNameResolutionNoResults in
        place of a name without a match. See ewsgraph._directory."""
        from ._directory import resolve_names

        return resolve_names(self.account, names, parent_folders, return_full_contact_data, search_scope,
                             shape)

    def expand_dl(self, distribution_list: Any) -> list[Any]:
        """exchangelib's protocol.expand_dl(): the members of a distribution group (its address or a
        DLMailbox), as Mailbox objects. Graph: /groups/{id}/members, permission GroupMember.Read.All."""
        from ._directory import expand_dl

        return expand_dl(self.account, distribution_list)

    def get_roomlists(self) -> Any:
        """exchangelib's protocol.get_roomlists(): the tenant's room lists, as RoomList objects.

        Graph: GET /places/microsoft.graph.roomlist, application permission Place.Read.All (a
        MissingPermission names it). A generator, as exchangelib's is."""
        for place in self._places("/places/microsoft.graph.roomlist"):
            yield RoomList(name=place.get("displayName"), email_address=place.get("emailAddress"))

    def get_rooms(self, roomlist: Any) -> Any:
        """exchangelib's protocol.get_rooms(roomlist): the rooms of a room list (its address or the
        RoomList), as Room objects. Graph: GET /places/{address}/microsoft.graph.roomlist/rooms."""
        from urllib.parse import quote

        address = getattr(roomlist, "email_address", roomlist)
        if not isinstance(address, str) or "@" not in address:
            raise ValueError(f"'roomlist' must be a room list's address or a RoomList, not {roomlist!r}")
        for place in self._places(f"/places/{quote(address, safe='@')}/microsoft.graph.roomlist/rooms"):
            yield Room(name=place.get("displayName"), email_address=place.get("emailAddress"))

    def _places(self, path: str) -> Any:
        from .contracts import GraphRequest
        from .errors import ErrorAccessDenied
        from .items._permissions import missing_permission

        try:
            yield from self.account.transport.paginate(GraphRequest("GET", path, mailbox=None))
        except ErrorAccessDenied as exc:
            raise missing_permission(exc, "Place.Read.All", self.account) from exc

    def close(self) -> None:
        """exchangelib's protocol.close(): closes the HTTP connections; the account stays usable and
        the next request opens new ones (connections are shared by the accounts of one Configuration)."""
        from .configuration import _close_own

        _close_own(self.account.config)

    def get_free_busy_info(self, accounts: Any, start: Any, end: Any, merged_free_busy_interval: int = 30,
                           requested_view: str = "DetailedMerged") -> Any:
        """Free/busy of several mailboxes (Graph's getSchedule): FreeBusyView objects, in order."""
        from ._availability import get_free_busy_info

        return get_free_busy_info(
            self.account, accounts, start, end, merged_free_busy_interval, requested_view
        )

    def __getattr__(self, name: str) -> Any:
        if name.startswith("_"):
            raise AttributeError(name)
        when, reason = self._METHODS.get(name, ("is not supported by ewsgraph", "ewsgraph has no Protocol."))

        def refused(*args: Any, **kwargs: Any) -> Any:
            raise refusal(f"account.protocol.{name}()", when, reason)

        return refused
