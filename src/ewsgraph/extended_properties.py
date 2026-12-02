"""exchangelib's ExtendedProperty (exchangelib.extended_properties) on Graph's extended properties.

A script defines a MAPI property the way exchangelib does and registers it on an item class:

    class FlagStatus(ExtendedProperty):
        property_tag = 0x1090
        property_type = "Integer"

    Message.register("flag_status", FlagStatus)
    for m in account.inbox.all():
        print(m.flag_status)

Graph keeps such properties in singleValueExtendedProperties and multiValueExtendedProperties (the
*Array types), each named by an id: "Integer 0x1090", "String {GUID} Name source_id",
"Binary {GUID} Id 0x3". ewsgraph builds the id from the class attributes, reads the registered
properties with the items ($expand, in the same request), writes them on save() and filters on them:

- reading and writing: every exchangelib property type, the value as exchangelib gives it (int,
  bool, str, bytes, Decimal, EWSDateTime, a list for the *Array types);
- filtering: String properties only, with exact, iexact, not, in, startswith, istartswith, contains
  and icontains. Graph answers HTTP 400 for a value restriction on any other type (Integer,
  Boolean, SystemTime, Binary: checked on the test tenant, 15.11.2026), so those filters are refused
  before any request. Graph compares extended string values without case, as EWS does; startswith
  and contains are then checked here with case;
- removing a property (setting it to None on a saved item) is refused: Graph has no way to delete
  an extended property.

Graph's ids differ from the ones it is asked for only in form (lower-case hex without leading zeros,
a lower-case GUID: "Integer 0x1090" comes back as "Integer 0x1090", "Binary 0x0FFF" as
"Binary 0xfff"), so values are matched by meaning, not by text.
"""

from __future__ import annotations

import base64
import datetime as dt
from decimal import Decimal
from typing import Any

from .errors import InvalidEnumValue

__all__ = ["ExtendedProperty", "ExternId", "Flag"]


class ExtendedProperty:
    """exchangelib's ExtendedProperty: define a subclass with the property's set and tag, name or id,
    and type, then register it on an item class (see the module docstring)."""

    DISTINGUISHED_SETS = {
        "Address",
        "Appointment",
        "CalendarAssistant",
        "Common",
        "InternetHeaders",
        "Meeting",
        "PublicStrings",
        "Sharing",
        "Task",
        "UnifiedMessaging",
    }
    PROPERTY_TYPES = {
        "ApplicationTime",
        "Binary",
        "BinaryArray",
        "Boolean",
        "CLSID",
        "CLSIDArray",
        "Currency",
        "CurrencyArray",
        "Double",
        "DoubleArray",
        "Float",
        "FloatArray",
        "Integer",
        "IntegerArray",
        "Long",
        "LongArray",
        "Short",
        "ShortArray",
        "SystemTime",
        "SystemTimeArray",
        "String",
        "StringArray",
    }
    # exchangelib's map (MS-OXPROPS, "Commonly used property sets"); Graph names a set by its GUID
    DISTINGUISHED_SET_NAME_TO_ID_MAP = {
        "Address": "00062004-0000-0000-c000-000000000046",
        "AirSync": "71035549-0739-4dcb-9163-00f0580dbbdf",
        "Appointment": "00062002-0000-0000-c000-000000000046",
        "CalendarAssistant": "11000e07-b51b-40d6-af21-caa85edab1d0",
        "Common": "00062008-0000-0000-c000-000000000046",
        "InternetHeaders": "00020386-0000-0000-c000-000000000046",
        "Log": "0006200a-0000-0000-c000-000000000046",
        "Mapi": "00020328-0000-0000-c000-000000000046",
        "Meeting": "6ed8da90-450b-101b-98da-00aa003f1305",
        "Messaging": "41f28f13-83f4-4114-a584-eedb5a6b0bff",
        "Note": "0006200e-0000-0000-c000-000000000046",
        "PostRss": "00062041-0000-0000-c000-000000000046",
        "PublicStrings": "00020329-0000-0000-c000-000000000046",
        "Remote": "00062014-0000-0000-c000-000000000046",
        "Report": "00062013-0000-0000-c000-000000000046",
        "Sharing": "00062040-0000-0000-c000-000000000046",
        "Task": "00062003-0000-0000-c000-000000000046",
        "UnifiedMessaging": "4442858e-a9e3-4e80-b900-317a210cc15b",
    }
    DISTINGUISHED_SET_ID_TO_NAME_MAP = {v: k for k, v in DISTINGUISHED_SET_NAME_TO_ID_MAP.items()}

    distinguished_property_set_id: str | None = None
    property_set_id: str | None = None
    property_tag: int | str | None = None  # 0x8000 or "0x8000"
    property_name: str | None = None
    property_id: int | str | None = None
    property_type = ""

    def __init__(self, *args: Any, **kwargs: Any):
        self.value = kwargs.pop("value") if "value" in kwargs else (args[0] if args else None)

    def __eq__(self, other: Any) -> bool:
        return type(self) is type(other) and self.value == other.value

    def __hash__(self) -> int:
        return hash((type(self), repr(self.value)))

    def __repr__(self) -> str:
        return f"{type(self).__name__}(value={self.value!r})"

    # --- exchangelib's checks of the class attributes ----------------------------------------------

    @classmethod
    def validate_cls(cls) -> None:
        if cls.distinguished_property_set_id:
            if cls.property_set_id or cls.property_tag:
                raise ValueError(
                    "When 'distinguished_property_set_id' is set, 'property_set_id' and 'property_tag' "
                    "must be None"
                )
            if not (cls.property_id or cls.property_name):
                raise ValueError(
                    "When 'distinguished_property_set_id' is set, 'property_id' or 'property_name' must "
                    "also be set"
                )
            if cls.distinguished_property_set_id not in cls.DISTINGUISHED_SETS:
                raise InvalidEnumValue(
                    f"Invalid value {cls.distinguished_property_set_id!r} for field "
                    f"'distinguished_property_set_id', must be one of {sorted(cls.DISTINGUISHED_SETS)}"
                )
        if cls.property_set_id:
            if cls.distinguished_property_set_id or cls.property_tag:
                raise ValueError(
                    "When 'property_set_id' is set, 'distinguished_property_set_id' and 'property_tag' "
                    "must be None"
                )
            if not (cls.property_id or cls.property_name):
                raise ValueError(
                    "When 'property_set_id' is set, 'property_id' or 'property_name' must also be set"
                )
        if cls.property_tag:
            if (
                cls.distinguished_property_set_id
                or cls.property_set_id
                or cls.property_name
                or cls.property_id
            ):
                raise ValueError("When 'property_tag' is set, only 'property_type' must be set")
            if 0x8000 <= cls.property_tag_as_int() <= 0xFFFE:
                raise ValueError(
                    f"'property_tag' value {cls.property_tag_as_hex()!r} is reserved for custom properties"
                )
        if cls.property_name:
            if cls.property_id or cls.property_tag:
                raise ValueError("When 'property_name' is set, 'property_id' and 'property_tag' must be None")
            if not (cls.distinguished_property_set_id or cls.property_set_id):
                raise ValueError(
                    "When 'property_name' is set, 'distinguished_property_set_id' or 'property_set_id' "
                    "must also be set"
                )
        if cls.property_id:
            if cls.property_name or cls.property_tag:
                raise ValueError("When 'property_id' is set, 'property_name' and 'property_tag' must be None")
            if not (cls.distinguished_property_set_id or cls.property_set_id):
                raise ValueError(
                    "When 'property_id' is set, 'distinguished_property_set_id' or 'property_set_id' must "
                    "also be set"
                )
        if cls.property_type not in cls.PROPERTY_TYPES:
            raise InvalidEnumValue(
                f"Invalid value {cls.property_type!r} for field 'property_type', must be one of "
                f"{sorted(cls.PROPERTY_TYPES)}"
            )

    def clean(self, version: Any = None) -> None:
        self.validate_cls()
        python_type = self.python_type()
        values = self.value if self.is_array_type() else [self.value]
        if self.is_array_type() and (
            isinstance(self.value, (str, bytes)) or not hasattr(self.value, "__iter__")
        ):
            raise TypeError(f"Field {type(self).__name__!r} value {self.value!r} must be of type {list}")
        for value in values:
            if not isinstance(value, python_type) or (python_type is int and isinstance(value, bool)):
                raise TypeError(
                    f"Field {type(self).__name__!r} value {value!r} must be of type {python_type}"
                )

    @classmethod
    def is_array_type(cls) -> bool:
        return cls.property_type.endswith("Array")

    @classmethod
    def property_tag_as_int(cls) -> int:
        tag = cls.property_tag
        return int(tag, base=16) if isinstance(tag, str) else int(tag)

    @classmethod
    def property_tag_as_hex(cls) -> str:
        return hex(cls.property_tag) if isinstance(cls.property_tag, int) else str(cls.property_tag)

    @classmethod
    def python_type(cls) -> type:
        from .fields import EWSDateTime

        base = cls.property_type[:-5] if cls.is_array_type() else cls.property_type
        return {
            "ApplicationTime": Decimal,
            "Binary": bytes,
            "Boolean": bool,
            "CLSID": str,
            "Currency": int,
            "Double": Decimal,
            "Float": Decimal,
            "Integer": int,
            "Long": int,
            "Short": int,
            "SystemTime": EWSDateTime,
            "String": str,
        }[base]

    # --- Graph --------------------------------------------------------------------------------------

    @classmethod
    def graph_collection(cls) -> str:
        return "multiValueExtendedProperties" if cls.is_array_type() else "singleValueExtendedProperties"

    @classmethod
    def graph_id(cls) -> str:
        """Graph's id of the property: "Integer 0x1090", "String {guid} Name x", "Binary {guid} Id 0x3"."""
        if cls.property_tag:
            return f"{cls.property_type} 0x{cls.property_tag_as_int():04x}"
        guid = (
            cls.property_set_id or cls.DISTINGUISHED_SET_NAME_TO_ID_MAP[cls.distinguished_property_set_id]
        ).lower()
        if cls.property_name:
            return f"{cls.property_type} {{{guid}}} Name {cls.property_name}"
        property_id = cls.property_id if isinstance(cls.property_id, int) else int(str(cls.property_id), 0)
        return f"{cls.property_type} {{{guid}}} Id 0x{property_id:x}"

    @classmethod
    def graph_key(cls) -> tuple:
        return _key(cls.graph_id())

    @classmethod
    def value_from_graph(cls, raw: Any) -> Any:
        if cls.is_array_type():
            return [_from_text(cls.python_type(), v) for v in raw or []]
        value = _from_text(cls.python_type(), raw)
        return "" if value is None and cls.python_type() is str else value

    @classmethod
    def value_to_graph(cls, value: Any) -> Any:
        instance = cls(value=value)
        instance.clean()
        if cls.is_array_type():
            return [_to_text(v) for v in value]
        return _to_text(value)


def _key(graph_id: str) -> tuple:
    """A Graph property id by meaning: Graph answers "Binary 0xfff" for "Binary 0x0FFF"."""
    kind, _, rest = graph_id.strip().partition(" ")
    rest = rest.strip()
    if rest.lower().startswith("0x"):
        return (kind.lower(), int(rest, 16))
    guid, _, named = rest.partition("}")
    how, _, what = named.strip().partition(" ")
    if how.lower() == "id":
        return (kind.lower(), guid.strip("{").lower(), "id", int(what, 0))
    return (kind.lower(), guid.strip("{").lower(), "name", what)


def _from_text(python_type: type, raw: Any) -> Any:
    from .fields import EWSDateTime

    if raw is None:
        return None
    if python_type is str:
        return str(raw)
    if raw == "":
        return None
    if python_type is bool:
        return str(raw).lower() == "true"
    if python_type is int:
        return int(raw)
    if python_type is Decimal:
        return Decimal(str(raw))
    if python_type is bytes:
        return base64.b64decode(raw)
    if python_type is EWSDateTime:
        return EWSDateTime.from_string(raw)
    return raw


def _to_text(value: Any) -> str:
    from .fields import UTC

    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, bytes):
        return base64.b64encode(value).decode("ascii")
    if isinstance(value, dt.datetime):
        return value.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    return str(value)


class ExternId(ExtendedProperty):
    """exchangelib's ExternId: an id from another system kept on the item."""

    property_set_id = "c11ff724-aa03-4555-9952-8fa248a11c3e"
    property_name = "External ID"
    property_type = "String"


class Flag(ExtendedProperty):
    """exchangelib's Flag (PR_FLAG_STATUS): None when not flagged, 1 completed, 2 flagged."""

    property_tag = 0x1090
    property_type = "Integer"
