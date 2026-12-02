"""exchangelib.queryset names: ``from ewsgraph.queryset import QuerySet, Q`` works (ewsgraph.query)."""

from __future__ import annotations

from .errors import DoesNotExist, MultipleObjectsReturned
from .query import Q, QuerySet

__all__ = ["DoesNotExist", "MultipleObjectsReturned", "Q", "QuerySet"]
