"""exchangelib's protocol.resolve_names() and protocol.expand_dl() on Graph's directory.

resolve_names: EWS's ResolveNames does an ambiguous name resolution (ANR): a name matches the start
of a recipient's display name, first name, last name or address, "first last" both names, and
"smtp:address" one address exactly. ewsgraph asks Graph the same of /users and mail-enabled /groups
(the directory, permissions User.Read.All and GroupMember.Read.All) and of the mailbox's contacts
(Contacts.Read), in EWS's order for the search scope. A name without a match gives
ErrorNameResolutionNoResults in its place in the list, as in exchangelib; at most 100 candidates per
name, as EWS (more: a warning, as exchangelib's).

expand_dl: the members of a distribution group (Graph /groups/{id}/members, one level, as EWS's
ExpandDL), as Mailbox objects: users "Mailbox", groups "PublicDL", mail contacts "Contact".
"""

from __future__ import annotations

import warnings
from typing import Any
from urllib.parse import quote

from . import errors
from .contracts import GraphRequest
from .fields import Mailbox

SEARCH_SCOPES = ("ActiveDirectory", "ActiveDirectoryContacts", "Contacts", "ContactsActiveDirectory")
SHAPES = ("IdOnly", "Default", "AllProperties")
DEFAULT_SCOPE = "ActiveDirectoryContacts"  # EWS's default SearchScope
CANDIDATES = 100  # EWS returns at most 100 candidates per name
NO_RESULTS = "No results were found."

USER_SELECT = (
    "id,displayName,mail,mailNickname,userPrincipalName,givenName,surname,jobTitle,department,companyName,"
    "officeLocation,businessPhones,mobilePhone,faxNumber,proxyAddresses,streetAddress,city,state,country,"
    "postalCode"
)
GROUP_SELECT = "id,displayName,mail,mailNickname,groupTypes,mailEnabled"
_TYPES = {
    "#microsoft.graph.user": "Mailbox",
    "#microsoft.graph.group": "PublicDL",
    "#microsoft.graph.orgContact": "Contact",
}


def _literal(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def _get(account: Any, path: str, params: dict, permission: str, *, mailbox: str | None = None) -> list[dict]:
    from .items._permissions import missing_permission

    request = GraphRequest("GET", path, params=params, mailbox=mailbox)
    try:
        return list(account.transport.paginate(request, limit=CANDIDATES + 1))
    except errors.ErrorAccessDenied as exc:
        raise missing_permission(exc, permission, account) from exc


def _name_filter(name: str, fields: tuple[str, ...], address_field: str | None) -> str:
    """ANR on Graph: the start of each field or of an smtp address, both names for "first last", or one
    address exactly ("smtp:...")."""
    if name.lower().startswith("smtp:"):
        address = _literal(name[5:].strip())
        return f"{address_field} eq {address}" if address_field else "false"
    value = _literal(name)
    parts = [f"startswith({field},{value})" for field in fields]
    parts.append(f"proxyAddresses/any(p:startswith(p,{_literal('smtp:' + name)}))")
    words = name.split()
    if len(words) == 2 and "givenName" in fields:
        first, last = (_literal(w) for w in words)
        parts.append(f"(startswith(givenName,{first}) and startswith(surname,{last}))")
        parts.append(f"(startswith(givenName,{last}) and startswith(surname,{first}))")
    return " or ".join(parts)


def _directory(account: Any, name: str) -> list[tuple[Mailbox, dict, str]]:
    """Users and mail-enabled groups that match, sorted by name as EWS lists them. EWS's Mailbox.name is
    the recipient's Exchange name, which Graph calls mailNickname (the alias): "VladimirGrigoryan" for
    the display name "Vladimir Grigoryan" on the test tenant, 15.11.2026."""
    users = _get(
        account,
        "/users",
        {
            "$filter": _name_filter(
                name,
                ("displayName", "givenName", "surname", "mail", "mailNickname", "userPrincipalName"),
                "mail",
            ),
            "$select": USER_SELECT,
            "$top": str(CANDIDATES),
        },
        "User.Read.All",
    )
    groups = _get(
        account,
        "/groups",
        {
            "$filter": "mailEnabled eq true and ("
            + _name_filter(name, ("displayName", "mail", "mailNickname"), "mail")
            + ")",
            "$select": GROUP_SELECT,
            "$top": str(CANDIDATES),
        },
        "GroupMember.Read.All",
    )
    found = [
        (Mailbox(name=_name(u), email_address=u["mail"], mailbox_type="Mailbox"), u, "user")
        for u in users
        if u.get("mail")
    ]
    found += [
        (Mailbox(name=_name(g), email_address=g["mail"], mailbox_type=_group_type(g)), g, "group")
        for g in groups
        if g.get("mail")
    ]
    found.sort(key=lambda entry: (entry[0].name or "").casefold())
    return found


def _name(row: dict) -> str | None:
    return row.get("mailNickname") or row.get("displayName")


def _group_type(group: dict) -> str:
    return "GroupMailbox" if "Unified" in (group.get("groupTypes") or ()) else "PublicDL"


def _contacts(account: Any, name: str, parent_folders: Any) -> list[tuple[Mailbox, Any]]:
    """The mailbox's contacts that match: one candidate per address, named as the address entry is, in
    Graph's order, as EWS gives them (test tenant, 15.11.2026). Graph filters a contact's addresses with eq
    only, so a contact matches by the start of its names, or by a whole address."""
    from . import _ids
    from .items import Contact
    from .properties import ItemId

    if name.lower().startswith("smtp:"):
        address = _literal(name[5:].strip())
        query = f"emailAddresses/any(a:a/address eq {address})"
    else:
        value = _literal(name)
        parts = [f"startswith({field},{value})" for field in ("displayName", "givenName", "surname")]
        if "@" in name:
            parts.append(f"emailAddresses/any(a:a/address eq {value})")
        query = " or ".join(parts)
    paths = []
    for folder in parent_folders or (account.contacts,):
        path = getattr(folder, "contacts_path", None)
        if path is None:
            raise ValueError(f"parent_folders must be contact folders, not {folder!r}")
        paths.append(path)
    found = []
    for path in paths:
        rows = _get(
            account,
            path,
            {"$filter": query, "$select": ",".join(Contact.default_select()), "$top": str(CANDIDATES)},
            "Contacts.Read",
            mailbox=account.primary_smtp_address,
        )
        rows.sort(key=lambda row: row.get("createdDateTime") or "", reverse=True)  # EWS: newest first
        for row in rows:
            contact = None
            for entry in row.get("emailAddresses") or ():
                if not entry.get("address"):
                    continue
                contact = contact or Contact.from_graph(row, account=account)
                mailbox = Mailbox(
                    name=entry.get("name") or entry["address"],
                    email_address=entry["address"],
                    mailbox_type="Contact",
                    item_id=ItemId(_ids.to_ews(row["id"]), _ids.to_ews(row.get("changeKey"))),
                )
                found.append((mailbox, contact))
    return found


def _directory_contact(row: dict, kind: str) -> Any:
    """exchangelib's Contact for a directory entry (return_full_contact_data), as EWS fills it from the
    directory (test tenant, 15.11.2026): names, job, office; every proxy address as EmailAddress1..3
    ("SIP:...", "SMTP:..."); the six directory phone labels, empty ones too; the business address."""
    from .indexed_properties import EmailAddress, PhoneNumber, PhysicalAddress
    from .items import Contact

    names = ("displayName", "givenName", "surname", "jobTitle", "department", "companyName", "officeLocation")
    contact = Contact.from_graph({key: row[key] for key in names if row.get(key) not in (None, [])})
    proxies = [p for p in row.get("proxyAddresses") or () if isinstance(p, str)]
    if not proxies and row.get("mail"):
        proxies = [f"SMTP:{row['mail']}"]
    contact.email_addresses = [
        EmailAddress(label=f"EmailAddress{n}", email=address)
        for n, address in enumerate(proxies[:3], start=1)
    ] or None
    if kind == "user":
        business = (row.get("businessPhones") or [None])[0]
        phones = {
            "BusinessFax": row.get("faxNumber"),
            "BusinessPhone": business,
            "MobilePhone": row.get("mobilePhone"),
        }
        contact.phone_numbers = [
            PhoneNumber(label=label, phone_number=phones.get(label))
            for label in (
                "AssistantPhone",
                "BusinessFax",
                "BusinessPhone",
                "HomePhone",
                "MobilePhone",
                "Pager",
            )
        ]
        parts = {key: row.get(key) for key in ("streetAddress", "city", "state", "country", "postalCode")}
        if any(parts.values()):
            contact.physical_addresses = [
                PhysicalAddress(
                    label="Business",
                    street=parts["streetAddress"],
                    city=parts["city"],
                    state=parts["state"],
                    country=parts["country"],
                    zipcode=parts["postalCode"],
                )
            ]
    return contact


def resolve_names(
    account: Any,
    names: Any,
    parent_folders: Any = None,
    return_full_contact_data: bool = False,
    search_scope: Any = None,
    shape: Any = None,
) -> list[Any]:
    if search_scope is not None and search_scope not in SEARCH_SCOPES:
        raise errors.InvalidEnumValue(
            f"'search_scope' {search_scope!r} must be one of {sorted(SEARCH_SCOPES)}"
        )
    if shape is not None and shape not in SHAPES:
        raise errors.InvalidEnumValue(f"'contact_data_shape' {shape!r} must be one of {sorted(SHAPES)}")
    if isinstance(names, str):
        raise ValueError("'names' must be a list of names, not a string")
    scope = search_scope or DEFAULT_SCOPE
    results: list[Any] = []
    for name in names:
        if not isinstance(name, str) or not name.strip():
            raise ValueError(f"'names' entries must be non-empty strings, not {name!r}")
        name = name.strip()
        directory: list[tuple[Mailbox, Any]] = []
        contacts: list[tuple[Mailbox, Any]] = []
        if scope != "Contacts":
            directory = [(m, _directory_contact(row, kind)) for m, row, kind in _directory(account, name)]
        if scope != "ActiveDirectory":
            contacts = _contacts(account, name, parent_folders)
        candidates = contacts + directory if scope.startswith("Contacts") else directory + contacts
        if not candidates:
            results.append(errors.ErrorNameResolutionNoResults(NO_RESULTS))
            continue
        if len(candidates) > CANDIDATES:
            warnings.warn(
                f"The ResolveNames service returns at most {CANDIDATES} candidates and does not support "
                "paging. You have reached this limit and have not received the exhaustive list of "
                "candidates.",
                stacklevel=3,
            )
            candidates = candidates[:CANDIDATES]
        for mailbox, contact in candidates:
            results.append((mailbox, contact) if return_full_contact_data else mailbox)
    return results


def expand_dl(account: Any, distribution_list: Any) -> list[Mailbox]:
    address = getattr(distribution_list, "email_address", distribution_list)
    if not isinstance(address, str) or "@" not in address:
        raise ValueError(f"'distribution_list' must be an address or a DLMailbox, not {distribution_list!r}")
    value = _literal(address)
    groups = _get(
        account,
        "/groups",
        {
            "$filter": f"mail eq {value} or proxyAddresses/any(p:p eq {_literal('smtp:' + address)})",
            "$select": GROUP_SELECT,
        },
        "GroupMember.Read.All",
    )
    if not groups:
        return _room_list_members(account, address)
    group_id = quote(groups[0]["id"], safe="")
    request = GraphRequest("GET", f"/groups/{group_id}/members", params={"$select": "id,displayName,mail"})
    from .items._permissions import missing_permission

    try:
        members = list(account.transport.paginate(request))
    except errors.ErrorAccessDenied as exc:
        raise missing_permission(exc, "GroupMember.Read.All", account) from exc
    result = []
    for member in members:
        kind = _TYPES.get(member.get("@odata.type"))
        if kind is None or not member.get("mail"):
            continue  # devices, service principals, users without a mailbox: not recipients
        result.append(
            Mailbox(name=member.get("displayName"), email_address=member["mail"], mailbox_type=kind)
        )
    return result


def _room_list_members(account: Any, address: str) -> list[Mailbox]:
    """A room list is not a Graph group (Exchange keeps it to itself: test tenant, 15.11.2026), but
    Graph's /places lists its rooms, as EWS's ExpandDL does. Not a room list either: not found."""
    request = GraphRequest("GET", f"/places/{quote(address, safe='@')}/microsoft.graph.roomlist/rooms")
    try:
        rooms = list(account.transport.paginate(request))
    except errors.GraphHTTPError as exc:
        if exc.status not in (400, 403, 404):
            raise
        raise errors.ErrorNameResolutionNoResults(NO_RESULTS) from None
    if not rooms:
        raise errors.ErrorNameResolutionNoResults(NO_RESULTS)
    return [
        Mailbox(name=r.get("displayName"), email_address=r.get("emailAddress"), mailbox_type="Mailbox")
        for r in rooms
        if r.get("emailAddress")
    ]
