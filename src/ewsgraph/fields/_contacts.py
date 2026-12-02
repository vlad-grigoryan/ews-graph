"""Contact values: Graph's contact properties <-> exchangelib's labelled entries and names.

What EWS (and so exchangelib) reads from a contact Graph wrote (checked on a tenant 14.11.2026):
- emailAddresses[0..2] are EmailAddress1..3, in that order; Graph's per-address "name" has no EWS
  counterpart in exchangelib and is left out. Graph keeps a plain list, not slots: a contact made in
  Outlook or EWS with an address in slot 2 only reads as EmailAddress1 (exchangelib: EmailAddress2);
- imAddresses[0..2] are ImAddress1..3;
- businessPhones[0..1] are BusinessPhone and BusinessPhone2, homePhones[0..1] HomePhone and
  HomePhone2, mobilePhone MobilePhone; EWS lists them in that order. Graph has no place for the
  other EWS phone labels (faxes, pager, assistant, primary, ...): saving one is refused, and one a
  contact got in Outlook or EWS is not in Graph's answer, so ewsgraph cannot show it;
- businessAddress / homeAddress / otherAddress are the Business / Home / Other PhysicalAddress
  (countryOrRegion is `country`, postalCode `zipcode`); an empty address is no entry;
- birthday is a date: Exchange keeps it at 11:59 UTC, which is also the time exchangelib sends
  (DateTimeBackedDateField, default_time 11:59), and exchangelib reads the date of the stored value;
- personalNotes is the contact's body, as plain text;
- CompleteName is built from title, givenName, middleName, surname, generation (suffix), initials,
  displayName (full_name), nickName and yomiGivenName / yomiSurname.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import replace
from typing import Any

from ..errors import UnsupportedFeature

PHONE_SLOTS = {  # exchangelib label -> (Graph property, index in it; None for a single value)
    "BusinessPhone": ("businessPhones", 0),
    "BusinessPhone2": ("businessPhones", 1),
    "HomePhone": ("homePhones", 0),
    "HomePhone2": ("homePhones", 1),
    "MobilePhone": ("mobilePhone", None),
}
ADDRESS_PROPERTIES = {"Business": "businessAddress", "Home": "homeAddress", "Other": "otherAddress"}
ADDRESS_PARTS = (("street", "street"), ("city", "city"), ("state", "state"), ("country", "countryOrRegion"),
                 ("zipcode", "postalCode"))
NAME_PARTS = (("title", "title"), ("first_name", "givenName"), ("middle_name", "middleName"),
              ("last_name", "surname"), ("suffix", "generation"), ("initials", "initials"),
              ("full_name", "displayName"), ("nickname", "nickName"), ("yomi_first_name", "yomiGivenName"),
              ("yomi_last_name", "yomiSurname"))
BIRTHDAY_TIME = "T11:59:00Z"

# One exchangelib field kept in several Graph properties: $select needs all of them.
COMPOSITE_PROPERTIES = {
    "phone_numbers": ("businessPhones", "homePhones", "mobilePhone"),
    "physical_addresses": tuple(ADDRESS_PROPERTIES.values()),
    "complete_name": tuple(graph for _, graph in NAME_PARTS),
}


def _text(value: Any) -> str | None:
    return value if isinstance(value, str) and value else None  # Graph's "" is exchangelib's None


def _labelled(entries: Any, cls: type, field: str) -> list[Any]:
    """Entries of one kind, each with its label (None becomes the default label, as on save)."""
    result = []
    for entry in entries or []:
        if isinstance(entry, str):
            entry = cls(**{field: entry})
        if not isinstance(entry, cls):
            raise ValueError(f"Expected {cls.__name__} entries, not {type(entry).__name__}")
        label = entry.label or cls.DEFAULT_LABEL
        if label not in cls.LABEL_CHOICES:
            raise ValueError(f"Invalid {cls.__name__} label {label!r}; expected one of {cls.LABEL_CHOICES}")
        if any(label == seen.label for seen in result):
            raise ValueError(f"Two {cls.__name__} entries with the label {label!r}")
        result.append(replace(entry, label=label))
    return result


def _numbered(entries: Any, cls: type, field: str) -> list[str]:
    """Values in label order (EmailAddress1, 2, 3 / ImAddress1, 2, 3): Graph keeps a plain list."""
    ordered = sorted(_labelled(entries, cls, field), key=lambda e: cls.LABEL_CHOICES.index(e.label))
    return [getattr(e, field) for e in ordered if getattr(e, field)]


# --- reading ---------------------------------------------------------------------------------------


def read_email_addresses(value: Any) -> list[Any] | None:
    from ..indexed_properties import EmailAddress

    found = [v.get("address") for v in value or [] if isinstance(v, dict) and v.get("address")]
    return [EmailAddress(label=f"EmailAddress{n}", email=a) for n, a in enumerate(found[:3], 1)] or None


def read_im_addresses(value: Any) -> list[Any] | None:
    from ..indexed_properties import ImAddress

    found = [v for v in value or [] if isinstance(v, str) and v]
    return [ImAddress(label=f"ImAddress{n}", im_address=a) for n, a in enumerate(found[:3], 1)] or None


def read_phone_numbers(item: dict[str, Any]) -> list[Any] | None:
    from ..indexed_properties import PhoneNumber

    result = []
    for label, (prop, index) in PHONE_SLOTS.items():
        value = item.get(prop)
        if index is not None:
            value = value[index] if isinstance(value, list) and len(value) > index else None
        if _text(value):
            result.append(PhoneNumber(label=label, phone_number=value))
    return result or None


def read_physical_addresses(item: dict[str, Any]) -> list[Any] | None:
    from ..indexed_properties import PhysicalAddress

    result = []
    for label, prop in ADDRESS_PROPERTIES.items():
        value = item.get(prop) or {}
        parts = {name: _text(value.get(graph)) for name, graph in ADDRESS_PARTS}
        if any(parts.values()):
            result.append(PhysicalAddress(label=label, **parts))
    return result or None


def read_complete_name(item: dict[str, Any]) -> Any:
    from ..properties import CompleteName

    parts = {name: _text(item.get(graph)) for name, graph in NAME_PARTS}
    return CompleteName(**parts) if any(parts.values()) else None


def read_birthday(value: Any) -> Any:
    from . import EWSDate

    return EWSDate.fromisoformat(value[:10]) if isinstance(value, str) and value else None


def read_composite(kind: str, item: dict[str, Any]) -> Any:
    return {"phone_numbers": read_phone_numbers, "physical_addresses": read_physical_addresses,
            "complete_name": read_complete_name}[kind](item)


# --- writing ---------------------------------------------------------------------------------------


def write_email_addresses(value: Any) -> list[dict[str, str]]:
    from ..indexed_properties import EmailAddress

    return [{"address": email} for email in _numbered(value, EmailAddress, "email")]


def write_im_addresses(value: Any) -> list[str]:
    from ..indexed_properties import ImAddress

    return _numbered(value, ImAddress, "im_address")


def write_phone_numbers(value: Any) -> dict[str, Any]:
    from ..indexed_properties import PhoneNumber

    slots: dict[str, Any] = {}
    for entry in _labelled(value, PhoneNumber, "phone_number"):
        if entry.label not in PHONE_SLOTS:
            raise UnsupportedFeature(
                f"A {entry.label} phone number cannot be saved: Graph's contact has business phones, home "
                "phones and a mobile phone only.",
                reason="Graph's contact has businessPhones, homePhones and mobilePhone; EWS's other phone "
                "labels have no Graph property.",
                replacement="label BusinessPhone, BusinessPhone2, HomePhone, HomePhone2 or MobilePhone",
            )
        if entry.phone_number:
            slots[entry.label] = entry.phone_number
    business = [slots[k] for k in ("BusinessPhone", "BusinessPhone2") if k in slots]
    home = [slots[k] for k in ("HomePhone", "HomePhone2") if k in slots]
    return {"businessPhones": business, "homePhones": home, "mobilePhone": slots.get("MobilePhone")}


def write_physical_addresses(value: Any) -> dict[str, Any]:
    from ..indexed_properties import PhysicalAddress

    result: dict[str, Any] = {prop: {} for prop in ADDRESS_PROPERTIES.values()}
    for entry in _labelled(value, PhysicalAddress, "street"):
        result[ADDRESS_PROPERTIES[entry.label]] = {
            graph: getattr(entry, name) for name, graph in ADDRESS_PARTS if getattr(entry, name) is not None
        }
    return result


def write_birthday(value: Any) -> str:
    if isinstance(value, dt.datetime):
        value = value.date()
    if not isinstance(value, dt.date):
        raise ValueError(f"Expected a date, not {type(value).__name__}")
    return value.isoformat() + BIRTHDAY_TIME


def write_composite(kind: str, value: Any) -> dict[str, Any]:
    if kind == "phone_numbers":
        return write_phone_numbers(value)
    if kind == "physical_addresses":
        return write_physical_addresses(value)
    raise ValueError(f"{kind} is read-only")
