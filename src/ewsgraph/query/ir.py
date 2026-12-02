"""Intermediate query representation between QuerySet/Q and the OData compiler.

Wave 0 shape. Stream C3 owns ewsgraph/query/ and may extend this module (new optional fields),
but must keep the names below, because spec/fixtures and the future npm port describe queries in
these terms.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Literal

# "exact" is exchangelib's plain `field=value` (EWS IsEqualTo, case-insensitive for text);
# "exact_case" is `field__exact=value` (EWS Contains FullString, case-sensitive).
LOOKUPS = (
    "exact",
    "exact_case",
    "gt",
    "gte",
    "lt",
    "lte",
    "range",
    "in",
    "startswith",
    "contains",
    "icontains",
    "iexact",
    "istartswith",
    "exists",
    "not",
)


@dataclass(frozen=True)
class Condition:
    field: str  # exchangelib field name
    lookup: str  # one of LOOKUPS
    value: Any


@dataclass(frozen=True)
class BoolOp:
    op: Literal["and", "or", "not"]
    children: tuple[Node, ...]


Node = Condition | BoolOp


@dataclass(frozen=True)
class OrderBy:
    field: str
    descending: bool = False


@dataclass(frozen=True)
class QueryIR:
    where: Any = None  # Node | None (the stub uses a tuple of Conditions)
    order_by: tuple[OrderBy, ...] = ()
    select: tuple[str, ...] | None = None  # exchangelib field names from .only()/.values()
    start: int = 0
    stop: int | None = None
    search: str | None = None  # KQL for $search (v0.2)
