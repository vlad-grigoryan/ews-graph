"""account.contacts and Contact. Offline (MockTransport).

The Graph behaviour these tests encode was checked on a tenant 14.11.2026 (docstrings of
ewsgraph.items._contact, ewsgraph.folders.contacts and ewsgraph.fields._contacts); the EWS side of the
field mapping is what exchangelib read from a contact Graph made.
"""

import pytest

from ewsgraph import Account, Configuration, Contact, EWSDate
from ewsgraph.errors import (
    ErrorFolderNotFound,
    InvalidQuery,
    MissingPermission,
    TransportError,
    UnsupportedFeature,
    UnsupportedField,
    UnsupportedQuery,
)
from ewsgraph.fields import Body
from ewsgraph.folders import Contacts
from ewsgraph.indexed_properties import EmailAddress, ImAddress, PhoneNumber, PhysicalAddress
from ewsgraph.properties import CompleteName
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
BASE = f"/users/{MAILBOX}"
DEFAULT = f"{BASE}/contactFolders/contacts/contacts"

ADA = {
    "id": "C1", "changeKey": "ck1", "displayName": "Ada Lovelace", "givenName": "Ada", "middleName": "M",
    "surname": "Lovelace", "nickName": "Countess", "initials": "A.L.", "generation": "Jr.", "title": "Dr.",
    "fileAs": "", "companyName": "Analytical Engines", "department": "", "jobTitle": "Programmer",
    "officeLocation": "R2", "profession": None, "manager": None, "assistantName": None, "spouseName": None,
    "children": ["Byron"], "businessHomePage": "https://example.com/ada", "birthday": "1815-12-10T11:59:00Z",
    "emailAddresses": [{"name": "Ada Work", "address": "ada@example.com"},
                       {"name": "ada2@example.com", "address": "ada2@example.com"}],
    "businessPhones": ["+1 111", "+1 112"], "homePhones": ["+1 222"], "mobilePhone": "+1 333",
    "imAddresses": ["sip:ada@example.com"],
    "homeAddress": {"street": "1 Home St", "city": "London", "countryOrRegion": "UK", "postalCode": "N1"},
    "businessAddress": {}, "otherAddress": {},
    "personalNotes": "Notes line 1\nline 2", "categories": ["Blue category"],
    "yomiGivenName": "ada", "yomiSurname": "lovelace",
    "createdDateTime": "2026-11-14T08:00:00Z", "lastModifiedDateTime": "2026-11-14T08:05:00Z",
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


def read_ada(account, transport, **extra):
    transport.add({"value": [{**ADA, **extra}]})
    contact = account.contacts.all()[0]
    transport.requests.clear()
    return contact


# --- reading ----------------------------------------------------------------------------------------


def test_contacts_are_read_from_the_default_folder(account, transport):
    transport.add({"value": [ADA]})
    (contact,) = account.contacts.all()
    request = transport.requests[0]
    assert (request.method, request.path) == ("GET", DEFAULT)
    select = request.params["$select"].split(",")
    for prop in ("businessPhones", "homePhones", "mobilePhone", "homeAddress", "otherAddress",
                 "yomiGivenName", "personalNotes", "changeKey"):
        assert prop in select
    assert type(contact) is Contact and (contact.id, contact.changekey) == ("C1", "ck1")
    assert contact.folder is account.contacts


def test_fields_read_as_exchangelib_reads_them(account, transport):
    c = read_ada(account, transport)
    assert (c.display_name, c.given_name, c.surname, c.company_name) == (
        "Ada Lovelace", "Ada", "Lovelace", "Analytical Engines")
    assert c.file_as is None and c.department is None  # Graph's "" is exchangelib's None
    assert c.children == ["Byron"]
    assert c.birthday == EWSDate(1815, 12, 10) and type(c.birthday) is EWSDate
    assert c.email_addresses == [EmailAddress(label="EmailAddress1", email="ada@example.com"),
                                 EmailAddress(label="EmailAddress2", email="ada2@example.com")]
    assert c.phone_numbers == [PhoneNumber(label="BusinessPhone", phone_number="+1 111"),
                               PhoneNumber(label="BusinessPhone2", phone_number="+1 112"),
                               PhoneNumber(label="HomePhone", phone_number="+1 222"),
                               PhoneNumber(label="MobilePhone", phone_number="+1 333")]
    assert c.physical_addresses == [PhysicalAddress(label="Home", street="1 Home St", city="London",
                                                    country="UK", zipcode="N1")]
    assert c.im_addresses == [ImAddress(label="ImAddress1", im_address="sip:ada@example.com")]
    assert c.body == "Notes line 1\nline 2" and type(c.body) is Body
    assert c.complete_name == CompleteName(
        title="Dr.", first_name="Ada", middle_name="M", last_name="Lovelace", suffix="Jr.", initials="A.L.",
        full_name="Ada Lovelace", nickname="Countess", yomi_first_name="ada", yomi_last_name="lovelace")
    assert repr(c.email_addresses[0]) == "EmailAddress(label='EmailAddress1', email='ada@example.com')"


def test_an_empty_contact_reads_none(account, transport):
    c = read_ada(account, transport, emailAddresses=[], businessPhones=[], homePhones=[], mobilePhone=None,
                 homeAddress={}, imAddresses=[], children=[], birthday=None, personalNotes="")
    assert c.email_addresses is c.phone_numbers is c.physical_addresses is c.im_addresses is None
    assert (c.children, c.birthday, c.body) == (None, None, None)


def test_fields_graph_has_not_explain_themselves(account, transport):
    c = read_ada(account, transport)
    with pytest.raises(UnsupportedField) as info:
        c.subject  # noqa: B018
    assert info.value.replacement == "display_name"
    with pytest.raises(UnsupportedField):
        c.attachments  # noqa: B018
    with pytest.raises(UnsupportedField) as info:
        c.phonetic_first_name  # noqa: B018
    assert "yomi" in info.value.replacement


# --- queries ----------------------------------------------------------------------------------------


def test_filters_compile_to_graph(account, transport):
    transport.add({"value": []}).add({"value": []}).add({"value": []})
    list(account.contacts.filter(given_name="Ada", company_name__startswith="Analytical"))
    list(account.contacts.filter(categories="Blue category"))
    list(account.contacts.filter(birthday__gte=EWSDate(1815, 1, 1)))
    filters = [r.params["$filter"] for r in transport.requests]
    assert filters[0] == "givenName eq 'Ada' and startswith(companyName,'Analytical')"
    assert filters[1] == "categories/any(c:c eq 'Blue category')"
    assert filters[2] == "birthday ge 1815-01-01T11:59:00Z"


def test_sorting_under_a_filter_gets_a_floor(account, transport):
    transport.add({"value": []}).add({"value": []})
    list(account.contacts.filter(surname__startswith="Love").order_by("display_name"))
    list(account.contacts.order_by("-surname"))
    first, second = transport.requests
    assert first.params["$filter"] == "displayName ge '' and startswith(surname,'Love')"  # InefficientFilter
    assert first.params["$orderby"] == "displayName asc"
    assert "$filter" not in second.params and second.params["$orderby"] == "surname desc"


def test_no_floor_where_it_would_drop_contacts(account, transport):
    # tenant 14.11.2026: "surname ge ''" leaves out a contact without a surname, and "or surname eq null"
    # does not bring it back
    with pytest.raises(UnsupportedQuery, match="surname"):
        list(account.contacts.filter(display_name__startswith="A").order_by("surname"))
    assert transport.requests == []


def test_entries_cannot_be_filtered_on_the_server(account):
    with pytest.raises((InvalidQuery, UnsupportedQuery, UnsupportedField)):
        list(account.contacts.filter(email_addresses="ada@example.com"))


def test_count_and_get_by_id(account, transport):
    transport.add({"value": [{"id": "C1"}], "@odata.count": 7})
    assert account.contacts.all().count() == 7
    transport.add(ADA)
    assert account.contacts.get(id="C1").display_name == "Ada Lovelace"
    assert transport.requests[-1].path == f"{DEFAULT}/C1"


# --- saving -----------------------------------------------------------------------------------------


def new_ada(account, **extra):
    fields = dict(
        display_name="Ada Lovelace", given_name="Ada", surname="Lovelace", birthday=EWSDate(1815, 12, 10),
        email_addresses=[EmailAddress(email="ada@example.com"), EmailAddress(label="EmailAddress2",
                                                                             email="ada2@example.com")],
        phone_numbers=[PhoneNumber(label="MobilePhone", phone_number="+1 333"),
                       PhoneNumber(label="BusinessPhone", phone_number="+1 111")],
        physical_addresses=[PhysicalAddress(label="Home", city="London", zipcode="N1")],
        im_addresses=[ImAddress(im_address="sip:ada@example.com")], body=Body("Notes"), children=["Byron"],
    )
    fields.update(extra)
    return Contact(folder=account.contacts, **fields)


def test_save_creates_the_contact_with_graph_properties(account, transport):
    contact = new_ada(account)
    assert contact.account is account  # exchangelib takes the account from the folder
    transport.add({"id": "NEW", "changeKey": "ck"}, status=201)
    assert contact.save() is contact
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", DEFAULT)
    body = request.json
    assert body["displayName"] == "Ada Lovelace" and body["birthday"] == "1815-12-10T11:59:00Z"
    assert body["emailAddresses"] == [{"address": "ada@example.com"}, {"address": "ada2@example.com"}]
    assert (body["businessPhones"], body["homePhones"], body["mobilePhone"]) == (["+1 111"], [], "+1 333")
    assert body["homeAddress"] == {"city": "London", "postalCode": "N1"} and body["businessAddress"] == {}
    assert body["imAddresses"] == ["sip:ada@example.com"]
    assert body["personalNotes"] == "Notes" and body["children"] == ["Byron"]
    assert "title" not in body  # complete_name is read-only
    assert (contact.id, contact.changekey) == ("NEW", "ck")


def test_display_name_is_required_as_in_exchangelib(account, transport):
    with pytest.raises(ValueError, match="'display_name' is a required field"):
        Contact(folder=account.contacts, given_name="Ada").save()
    assert transport.requests == []


def test_a_phone_graph_has_no_place_for_is_refused_before_any_request(account, transport):
    for label in ("BusinessFax", None):  # None: exchangelib's default label, PrimaryPhone
        contact = new_ada(account, phone_numbers=[PhoneNumber(label=label, phone_number="+1 999")])
        with pytest.raises(UnsupportedFeature, match="Fax|PrimaryPhone") as info:
            contact.save()
        assert "MobilePhone" in info.value.replacement
    assert transport.requests == []


def test_two_entries_with_one_label_are_refused(account):
    contact = new_ada(account, email_addresses=[EmailAddress(email="a@x.com"), EmailAddress(email="b@x.com")])
    with pytest.raises(ValueError, match="EmailAddress1"):
        contact.save()


def test_an_update_patches_only_changed_fields(account, transport):
    c = read_ada(account, transport)
    c.job_title = "Analyst"
    c.phone_numbers = [PhoneNumber(label="HomePhone", phone_number="+1 999")]
    transport.add({"id": "C1", "changeKey": "ck2"})
    c.save()
    request = transport.requests[0]
    assert (request.method, request.path) == ("PATCH", f"{BASE}/contacts/C1")
    assert request.json == {"jobTitle": "Analyst", "businessPhones": [], "homePhones": ["+1 999"],
                            "mobilePhone": None}
    assert c.changekey == "ck2"
    c.save()
    assert len(transport.requests) == 1  # nothing changed since


def test_clearing_fields(account, transport):
    c = read_ada(account, transport)
    c.email_addresses = None
    c.birthday = None
    c.physical_addresses = None
    transport.add({"id": "C1"})
    c.save()
    assert transport.requests[0].json == {
        "birthday": None, "emailAddresses": [], "businessAddress": {}, "homeAddress": {}, "otherAddress": {}}


def test_a_contact_in_a_subfolder_is_created_there(account, transport):
    transport.add({"value": [{"id": "F1", "displayName": "Clients", "parentFolderId": "P"}]})
    folder = account.contacts / "clients"  # case-insensitive, as in exchangelib
    transport.add({"id": "NEW"}, status=201)
    Contact(folder=folder, display_name="Bob").save()
    assert transport.requests[-1].path == f"{BASE}/contactFolders/F1/contacts"


def test_an_unknown_outcome_says_where_to_look(account, transport):
    lost = TransportError("read timeout")
    lost.outcome_unknown = True
    transport.add_error(lost)
    with pytest.raises(TransportError, match="look for it there"):
        new_ada(account).save()


def test_save_needs_contacts_readwrite(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        new_ada(account).save()
    assert info.value.required == ("Contacts.ReadWrite",)


# --- refresh, delete, what Graph cannot do ------------------------------------------------------------


def test_refresh_reloads_the_contact(account, transport):
    c = read_ada(account, transport)
    c.job_title = "local"
    transport.add({**ADA, "jobTitle": "Analyst", "changeKey": "ck9"})
    assert c.refresh() is c and (c.job_title, c.changekey) == ("Analyst", "ck9")
    assert transport.requests[0].path == f"{BASE}/contacts/C1"


def test_delete_purges_and_move_to_trash_deletes(account, transport):
    c = read_ada(account, transport)
    transport.add(None, status=204)
    c.delete()
    purge = transport.requests[0]
    assert (purge.method, purge.path) == ("POST", f"{BASE}/contacts/C1/permanentDelete")
    assert c.id is None
    c = read_ada(account, transport)
    transport.add(None, status=204)
    c.move_to_trash()
    assert (transport.requests[0].method, transport.requests[0].path) == ("DELETE", f"{BASE}/contacts/C1")
    assert c.folder is account.trash


def test_what_graph_cannot_do_is_refused(account, transport):
    c = read_ada(account, transport)
    for call in (c.soft_delete, lambda: c.move(account.contacts), lambda: c.copy(account.contacts),
                 account.contacts.people):
        with pytest.raises(UnsupportedFeature):
            call()
    assert transport.requests == []


# --- folders ----------------------------------------------------------------------------------------


def test_the_default_folder_and_its_children(account, transport):
    transport.add({"id": "DEF", "displayName": "Contacts"})
    assert account.contacts.name == "Contacts" and account.contacts.id == "DEF"
    transport.add({"value": [{"id": "F1", "displayName": "Clients", "parentFolderId": "DEF"}]})
    (child,) = account.contacts.children
    assert (child.name, child.id, child.parent) == ("Clients", "F1", account.contacts)
    transport.add({"value": [{"id": "F2", "displayName": "VIP", "parentFolderId": "F1"}]})
    assert [f.name for f in child.children] == ["VIP"]
    assert transport.requests[-1].path == f"{BASE}/contactFolders/F1/childFolders"
    transport.add({"value": []})
    with pytest.raises(ErrorFolderNotFound):
        account.contacts / "missing"  # noqa: B018


def test_folders_are_created_renamed_and_deleted(account, transport):
    transport.add({"id": "F1", "displayName": "Clients"}, status=201)
    folder = Contacts(parent=account.contacts, name="Clients").save()
    assert (transport.requests[0].method, transport.requests[0].path) == ("POST", f"{BASE}/contactFolders")
    transport.add({"id": "F2", "displayName": "VIP"}, status=201)
    Contacts(parent=folder, name="VIP").save()
    assert transport.requests[1].path == f"{BASE}/contactFolders/F1/childFolders"
    folder.name = "Customers"
    transport.add({"id": "F1", "displayName": "Customers"})
    folder.save()
    rename = transport.requests[2]
    assert (rename.method, rename.json) == ("PATCH", {"displayName": "Customers"})
    transport.add(None, status=204)
    folder.delete()
    assert transport.requests[3].path == f"{BASE}/contactFolders/F1/permanentDelete"
    with pytest.raises(UnsupportedFeature):
        account.contacts.delete()
