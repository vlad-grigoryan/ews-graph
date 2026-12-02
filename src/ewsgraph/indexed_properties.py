"""exchangelib's contact entries (exchangelib.indexed_properties): e-mail, IM, phone and postal entries.

Each one carries a label, as in EWS (EmailAddress1, BusinessPhone, Home, ...). As in exchangelib, the
constructor takes keywords only, the label stays None until the contact is saved (then it becomes
the class's default label), and repr() shows the fields that are set. Graph keeps the entries in
plain properties instead (emailAddresses, imAddresses, businessPhones, homePhones, mobilePhone,
businessAddress, homeAddress, otherAddress); ewsgraph.fields converts between the two. Graph has no
place for some EWS labels (faxes, pager, assistant phone, ...): ewsgraph refuses to save those.
"""

from __future__ import annotations

from dataclasses import dataclass, fields
from typing import ClassVar


class _Entry:
    DEFAULT_LABEL: ClassVar[str]

    def __repr__(self) -> str:
        shown = ", ".join(
            f"{f.name}={getattr(self, f.name)!r}" for f in fields(self) if getattr(self, f.name) is not None
        )
        return f"{type(self).__name__}({shown})"


@dataclass(eq=True, repr=False, kw_only=True)
class EmailAddress(_Entry):
    LABEL_CHOICES: ClassVar[tuple[str, ...]] = ("EmailAddress1", "EmailAddress2", "EmailAddress3")

    DEFAULT_LABEL: ClassVar[str] = "EmailAddress1"
    label: str | None = None
    email: str | None = None


@dataclass(eq=True, repr=False, kw_only=True)
class ImAddress(_Entry):
    LABEL_CHOICES: ClassVar[tuple[str, ...]] = ("ImAddress1", "ImAddress2", "ImAddress3")

    DEFAULT_LABEL: ClassVar[str] = "ImAddress1"
    label: str | None = None
    im_address: str | None = None


@dataclass(eq=True, repr=False, kw_only=True)
class PhoneNumber(_Entry):
    LABEL_CHOICES: ClassVar[tuple[str, ...]] = (
        "AssistantPhone",
        "BusinessFax",
        "BusinessPhone",
        "BusinessPhone2",
        "Callback",
        "CarPhone",
        "CompanyMainPhone",
        "HomeFax",
        "HomePhone",
        "HomePhone2",
        "Isdn",
        "MobilePhone",
        "OtherFax",
        "OtherTelephone",
        "Pager",
        "PrimaryPhone",
        "RadioPhone",
        "Telex",
        "TtyTddPhone",
    )

    DEFAULT_LABEL: ClassVar[str] = "PrimaryPhone"  # exchangelib's; Graph has no primary phone
    label: str | None = None
    phone_number: str | None = None


@dataclass(eq=True, repr=False, kw_only=True)
class PhysicalAddress(_Entry):
    LABEL_CHOICES: ClassVar[tuple[str, ...]] = ("Business", "Home", "Other")

    DEFAULT_LABEL: ClassVar[str] = "Business"
    label: str | None = None
    street: str | None = None
    city: str | None = None
    state: str | None = None
    country: str | None = None
    zipcode: str | None = None


__all__ = ["EmailAddress", "ImAddress", "PhoneNumber", "PhysicalAddress"]
