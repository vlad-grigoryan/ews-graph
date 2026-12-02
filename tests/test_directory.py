"""account.protocol.resolve_names() and expand_dl() on Graph's directory (ewsgraph._directory), offline."""

from __future__ import annotations

import pytest

from ewsgraph import errors
from ewsgraph.items import Contact
from ewsgraph.properties import DLMailbox, ItemId, Mailbox
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

USER = {
    "id": "u1",
    "displayName": "Vladimir Grigoryan",
    "mailNickname": "VladimirGrigoryan",
    "mail": "vg@example.com",
    "givenName": "Vladimir",
    "surname": "Grigoryan",
    "jobTitle": "CEO",
    "businessPhones": ["123"],
    "proxyAddresses": ["SMTP:vg@example.com", "smtp:v@example.com"],
    "streetAddress": "Main 1",
    "city": "Goris",
    "postalCode": "3201",
}
ROOM = {"id": "u2", "displayName": "Room 1", "mailNickname": "room-1", "mail": "room-1@example.com"}
NO_MAIL = {"id": "u3", "displayName": "Vlad Unlicensed", "mailNickname": "vlad"}
GROUP = {
    "id": "g1",
    "displayName": "Team list",
    "mailNickname": "team",
    "mail": "team@example.com",
    "groupTypes": [],
    "mailEnabled": True,
}
UNIFIED = {
    "id": "g2",
    "displayName": "All Company",
    "mailNickname": "allcompany",
    "mail": "all@example.com",
    "groupTypes": ["Unified"],
    "mailEnabled": True,
}
CONTACT = {
    "id": "C-1",
    "changeKey": "K",
    "displayName": "Ada Lovelace",
    "givenName": "Ada",
    "createdDateTime": "2026-11-14T08:00:00Z",
    "emailAddresses": [
        {"name": "Ada", "address": "ada@example.com"},
        {"name": "ada.home@example.com", "address": "ada.home@example.com"},
    ],
}
NEWER = {
    "id": "C-2",
    "displayName": "Ada Newer",
    "createdDateTime": "2026-11-15T08:00:00Z",
    "emailAddresses": [{"address": "newer@example.com"}],
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def queue(transport, users=(), groups=(), contacts=None):
    transport.add({"value": list(users)}).add({"value": list(groups)})
    if contacts is not None:
        transport.add({"value": list(contacts)})


def test_default_scope_asks_the_directory_then_the_contacts(account, transport):
    queue(transport, users=[USER, ROOM, NO_MAIL], groups=[GROUP], contacts=[CONTACT])
    result = account.protocol.resolve_names(["Vlad"])
    users, groups, contacts = transport.requests
    assert users.path == "/users" and groups.path == "/groups"
    assert contacts.path == f"/users/{MAILBOX}/contactFolders/contacts/contacts"
    assert "startswith(mailNickname,'Vlad')" in users.params["$filter"]
    assert "proxyAddresses/any(p:startswith(p,'smtp:Vlad'))" in users.params["$filter"]
    assert groups.params["$filter"].startswith("mailEnabled eq true and (")
    assert [(m.name, m.email_address, m.mailbox_type) for m in result] == [
        ("room-1", "room-1@example.com", "Mailbox"),  # by Exchange's name (mailNickname), as EWS
        ("team", "team@example.com", "PublicDL"),
        ("VladimirGrigoryan", "vg@example.com", "Mailbox"),
        ("Ada", "ada@example.com", "Contact"),  # one per address, named as the address entry
        ("ada.home@example.com", "ada.home@example.com", "Contact"),
    ]
    assert result[3].item_id == ItemId("C/1", "K")


def test_a_name_without_a_match_gives_the_exchangelib_error_in_its_place(account, transport):
    queue(transport, contacts=[])
    queue(transport, users=[USER], contacts=[])
    first, second = account.protocol.resolve_names(["nobody", "Vladimir"])
    assert isinstance(first, errors.ErrorNameResolutionNoResults)
    assert second.email_address == "vg@example.com"


def test_smtp_prefix_matches_one_address_exactly(account, transport):
    queue(transport, users=[USER], contacts=[])
    account.protocol.resolve_names(["smtp:vg@example.com"])
    users, groups, contacts = transport.requests
    assert users.params["$filter"] == "mail eq 'vg@example.com'"
    assert contacts.params["$filter"] == "emailAddresses/any(a:a/address eq 'vg@example.com')"


def test_first_and_last_name(account, transport):
    queue(transport, contacts=[])
    account.protocol.resolve_names(["Vladimir Grigoryan"])
    query = transport.requests[0].params["$filter"]
    assert "(startswith(givenName,'Vladimir') and startswith(surname,'Grigoryan'))" in query
    assert "(startswith(givenName,'Grigoryan') and startswith(surname,'Vladimir'))" in query


def test_quotes_are_escaped(account, transport):
    queue(transport, contacts=[])
    account.protocol.resolve_names(["O'Brien"])
    assert "startswith(displayName,'O''Brien')" in transport.requests[0].params["$filter"]


def test_scopes(account, transport):
    transport.add({"value": [CONTACT, NEWER]})
    result = account.protocol.resolve_names(["Ada"], search_scope="Contacts")
    assert len(transport.requests) == 1
    assert [m.email_address for m in result] == [
        "newer@example.com",
        "ada@example.com",
        "ada.home@example.com",
    ]  # newest contact first
    transport.requests.clear()
    queue(transport, users=[USER])
    assert [
        m.mailbox_type for m in account.protocol.resolve_names(["V"], search_scope="ActiveDirectory")
    ] == ["Mailbox"]
    assert len(transport.requests) == 2
    transport.requests.clear()
    queue(transport, users=[USER], contacts=[CONTACT])
    result = account.protocol.resolve_names(["A"], search_scope="ContactsActiveDirectory")
    assert [m.mailbox_type for m in result] == ["Contact", "Contact", "Mailbox"]


def test_full_contact_data(account, transport):
    queue(transport, users=[USER], groups=[UNIFIED], contacts=[CONTACT])
    (group, group_contact), (user, user_contact), (ada, ada_contact), _ = account.protocol.resolve_names(
        ["a"], return_full_contact_data=True
    )
    assert group.mailbox_type == "GroupMailbox" and group_contact.display_name == "All Company"
    assert user_contact.display_name == "Vladimir Grigoryan" and user_contact.job_title == "CEO"
    assert [(e.label, e.email) for e in user_contact.email_addresses] == [
        ("EmailAddress1", "SMTP:vg@example.com"),
        ("EmailAddress2", "smtp:v@example.com"),
    ]
    assert [(p.label, p.phone_number) for p in user_contact.phone_numbers] == [
        ("AssistantPhone", None),
        ("BusinessFax", None),
        ("BusinessPhone", "123"),
        ("HomePhone", None),
        ("MobilePhone", None),
        ("Pager", None),
    ]
    (address,) = user_contact.physical_addresses
    assert (address.label, address.street, address.city, address.zipcode) == (
        "Business",
        "Main 1",
        "Goris",
        "3201",
    )
    assert isinstance(ada_contact, Contact) and ada_contact.id == "C/1"


@pytest.mark.parametrize(
    "kwargs, error",
    [
        ({"search_scope": "Everywhere"}, errors.InvalidEnumValue),
        ({"shape": "Huge"}, errors.InvalidEnumValue),
    ],
)
def test_bad_arguments_fail_before_any_request(account, transport, kwargs, error):
    with pytest.raises(error):
        account.protocol.resolve_names(["x"], **kwargs)
    with pytest.raises(ValueError):
        account.protocol.resolve_names("x")
    assert transport.requests == []


def test_more_than_100_candidates_warns(account, transport):
    users = [{"id": f"u{n}", "mailNickname": f"user{n:03}", "mail": f"u{n}@example.com"} for n in range(101)]
    queue(transport, users=users, contacts=[])
    with pytest.warns(UserWarning, match="at most 100 candidates"):
        result = account.protocol.resolve_names(["user"])
    assert len(result) == 100


def test_directory_403_names_the_permission(account, transport):
    transport.add(
        {"error": {"code": "Authorization_RequestDenied", "message": "Insufficient privileges"}}, status=403
    )
    with pytest.raises(errors.MissingPermission) as info:
        account.protocol.resolve_names(["x"])
    assert info.value.required == ("User.Read.All",)


# --- expand_dl -----------------------------------------------------------------------------------------


def test_expand_dl_lists_the_members(account, transport):
    transport.add({"value": [GROUP]})
    transport.add(
        {
            "value": [
                {
                    "@odata.type": "#microsoft.graph.user",
                    "id": "u1",
                    "displayName": "Vladimir",
                    "mail": "vg@example.com",
                },
                {
                    "@odata.type": "#microsoft.graph.group",
                    "id": "g9",
                    "displayName": "Nested",
                    "mail": "n@example.com",
                },
                {
                    "@odata.type": "#microsoft.graph.orgContact",
                    "id": "o1",
                    "displayName": "Ext",
                    "mail": "e@other.com",
                },
                {"@odata.type": "#microsoft.graph.user", "id": "u3", "displayName": "No mailbox"},
                {"@odata.type": "#microsoft.graph.device", "id": "d1", "displayName": "Laptop"},
            ]
        }
    )
    members = account.protocol.expand_dl("team@example.com")
    lookup, listing = transport.requests
    assert (
        lookup.params["$filter"]
        == "mail eq 'team@example.com' or proxyAddresses/any(p:p eq 'smtp:team@example.com')"
    )
    assert listing.path == "/groups/g1/members"
    assert members == [
        Mailbox(name="Vladimir", email_address="vg@example.com", mailbox_type="Mailbox"),
        Mailbox(name="Nested", email_address="n@example.com", mailbox_type="PublicDL"),
        Mailbox(name="Ext", email_address="e@other.com", mailbox_type="Contact"),
    ]


def test_expand_dl_takes_a_dlmailbox(account, transport):
    transport.add({"value": [GROUP]}).add({"value": []})
    assert (
        account.protocol.expand_dl(DLMailbox(email_address="team@example.com", mailbox_type="PublicDL")) == []
    )


def test_a_room_list_is_expanded_through_places(account, transport):
    transport.add({"value": []})
    transport.add({"value": [{"displayName": "Room 1", "emailAddress": "room-1@example.com"}]})
    members = account.protocol.expand_dl("rooms@example.com")
    assert transport.requests[1].path == "/places/rooms@example.com/microsoft.graph.roomlist/rooms"
    assert members == [Mailbox(name="Room 1", email_address="room-1@example.com", mailbox_type="Mailbox")]


def test_an_unknown_list_is_not_found(account, transport):
    transport.add({"value": []}).add({"error": {"code": "ErrorItemNotFound", "message": "x"}}, status=404)
    with pytest.raises(errors.ErrorNameResolutionNoResults):
        account.protocol.expand_dl("nope@example.com")
    with pytest.raises(ValueError):
        account.protocol.expand_dl("not an address")
