"""Item.register() / deregister(): exchangelib's registered ExtendedProperty fields on ewsgraph's items
(see ewsgraph.extended_properties for the Graph side).

A registered name is a field of the class it was registered on and of its subclasses
(Item.register() reaches every item class): get_field() returns an ExtendedPropertyField, the item
has the attribute (None until read or set), queries read it with the item ($expand), save() writes
it, filter() takes it (String properties).
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from ..errors import UnsupportedFeature

_OWN = "_extended_own"  # {name: ExtendedProperty subclass} registered on that very class


@dataclass(frozen=True)
class ExtendedPropertyField:
    """A registered ExtendedProperty as a field: what to $expand, how to read and write its value."""

    name: str
    prop: type
    flaggable: bool = False  # a message: Graph has flag/flagStatus for PR_FLAG_STATUS
    event: bool = False  # an event: Graph's iCalUId is PidLidGlobalObjectId
    read_only: bool = False
    sortable: bool = False
    kind: str = "extended"

    @property
    def graph_property(self) -> str:
        return self.prop.graph_collection()

    @property
    def graph_properties(self) -> tuple[str, ...]:
        return ()  # nothing for $select: the value comes through $expand

    @property
    def is_flag(self) -> bool:
        """PR_FLAG_STATUS (exchangelib's Flag) on a message: filtered through Graph's flag/flagStatus."""
        return (
            self.flaggable
            and self.prop.property_type == "Integer"
            and bool(self.prop.property_tag)
            and self.prop.property_tag_as_int() == 0x1090
        )

    @property
    def is_global_object_id(self) -> bool:
        """PidLidGlobalObjectId (Meeting set, id 3) on an event: its bytes are the event's iCalUId, which
        Graph filters (test tenant, 15.11.2026)."""
        prop = self.prop
        guid = prop.property_set_id or prop.DISTINGUISHED_SET_NAME_TO_ID_MAP.get(
            prop.distinguished_property_set_id or ""
        )
        property_id = (
            prop.property_id
            if isinstance(prop.property_id, int) or prop.property_id is None
            else int(str(prop.property_id), 0)
        )
        return (
            self.event
            and prop.property_type == "Binary"
            and property_id == 3
            and str(guid or "").lower() == prop.DISTINGUISHED_SET_NAME_TO_ID_MAP["Meeting"]
        )

    @property
    def filter_path(self) -> str | None:
        # Graph filters an extended property on its value for String properties only
        if self.is_global_object_id:
            return "iCalUId"
        if self.is_flag:
            return "flag/flagStatus"
        return None if self.prop.property_type != "String" else self.prop.graph_collection()

    def expand(self) -> str:
        return f"id eq '{self.prop.graph_id()}'"

    def from_graph(self, data: dict[str, Any]) -> Any:
        key = self.prop.graph_key()
        from ..extended_properties import _key

        for entry in data.get(self.prop.graph_collection()) or []:
            if _key(str(entry.get("id", ""))) == key:
                return self.prop.value_from_graph(entry.get("value"))
        return None

    def to_graph(self, value: Any) -> dict[str, Any]:
        if value is None:
            raise UnsupportedFeature(
                f"Removing the extended property {self.name!r} is not supported: Graph cannot delete an "
                "extended property.",
                reason="Graph sets extended properties but has no way to remove one",
                replacement=f"set {self.name} to an empty value instead of None",
            )
        return {
            self.prop.graph_collection(): [
                {"id": self.prop.graph_id(), "value": self.prop.value_to_graph(value)}
            ]
        }

    def condition(self, lookup: str, value: Any) -> str:
        """Graph's $filter for a lookup on a String property (see extended_properties), or on a
        message's flag status through Graph's flag/flagStatus (1 complete, 2 flagged)."""
        from ..query import _text_literal

        if self.is_global_object_id:

            def literal(raw: Any) -> str:
                if not isinstance(raw, (bytes, bytearray)):
                    from ..errors import InvalidQuery

                    raise InvalidQuery(f"A GlobalObjectId is bytes, not {type(raw).__name__}")
                return f"'{bytes(raw).hex().upper()}'"

            if lookup == "in":
                return "(" + " or ".join(f"iCalUId eq {literal(v)}" for v in value) + ")"
            return f"iCalUId {'ne' if lookup == 'not' else 'eq'} {literal(value)}"
        if self.is_flag:
            if lookup == "in":
                return "(" + " or ".join(f"flag/flagStatus eq '{_flag_value(v)}'" for v in value) + ")"
            return f"flag/flagStatus {'ne' if lookup == 'not' else 'eq'} '{_flag_value(value)}'"
        head = f"{self.prop.graph_collection()}/Any(ep: ep/id eq '{self.prop.graph_id()}' and "
        if lookup == "in":
            return "(" + " or ".join(f"{head}ep/value eq {_text_literal(v)})" for v in value) + ")"
        if lookup in ("istartswith", "startswith"):
            return f"{head}startswith(ep/value, {_text_literal(value)}))"
        if lookup in ("icontains", "contains"):
            return f"{head}contains(ep/value, {_text_literal(value)}))"
        operator = {"exact": "eq", "iexact": "eq", "not": "ne"}[lookup]
        return f"{head}ep/value {operator} {_text_literal(value)})"


_FLAG_STATUS = {1: "complete", 2: "flagged"}  # MS-OXOFLAG PidTagFlagStatus; absent: not flagged


def _flag_value(value: Any) -> str:
    from ..errors import InvalidQuery

    if value not in _FLAG_STATUS or isinstance(value, bool):
        raise InvalidQuery(
            f"A flag status is 1 (completed) or 2 (flagged), not {value!r}; an unflagged message has none"
        )
    return _FLAG_STATUS[value]


def registered(cls: type) -> dict[str, type]:
    """Every name registered on the class or a base class: {name: ExtendedProperty subclass}."""
    found: dict[str, type] = {}
    for klass in reversed(cls.__mro__):
        found.update(vars(klass).get(_OWN, {}))
    return found


def fields(cls: type) -> dict[str, ExtendedPropertyField]:
    spec = getattr(cls, "_SPEC", "")
    return {
        name: ExtendedPropertyField(name, prop, spec == "message", spec == "calendar_item")
        for name, prop in registered(cls).items()
    }


def expand_param(cls: type, names: Any = None) -> str | None:
    """$expand for the registered properties among `names` (None: all of them)."""
    chosen = [f for name, f in fields(cls).items() if names is None or name in names]
    parts = []
    for collection in ("singleValueExtendedProperties", "multiValueExtendedProperties"):
        ids = [f.expand() for f in chosen if f.graph_property == collection]
        if ids:
            parts.append(f"{collection}($filter={' or '.join(ids)})")
    return ",".join(parts) or None


def register(cls: type, attr_name: str, attr_cls: type) -> None:
    from ..extended_properties import ExtendedProperty

    try:
        cls.get_field(attr_name)
    except Exception:
        pass
    else:
        raise ValueError(f"'attr_name' {attr_name!r} is already registered")
    if not (isinstance(attr_cls, type) and issubclass(attr_cls, ExtendedProperty)):
        raise TypeError(f"'attr_cls' {attr_cls!r} must be a subclass of type {ExtendedProperty}")
    attr_cls.validate_cls()
    own = dict(vars(cls).get(_OWN, {}))
    own[attr_name] = attr_cls
    setattr(cls, _OWN, own)


def deregister(cls: type, attr_name: str) -> None:
    own = dict(vars(cls).get(_OWN, {}))
    if attr_name not in own:
        if attr_name in registered(cls):
            raise ValueError(f"{attr_name!r} is registered on a base class of {cls.__name__}")
        raise ValueError(f"{attr_name!r} is not registered")
    del own[attr_name]
    setattr(cls, _OWN, own)
