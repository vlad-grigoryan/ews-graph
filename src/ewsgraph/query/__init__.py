"""Immutable query expressions compiled to Microsoft Graph OData parameters.

Lookups as in exchangelib: ``field=value``, ``__exact``, ``__iexact``, ``__contains``, ``__icontains``,
``__startswith``, ``__istartswith``, ``__gt/__gte/__lt/__lte``, ``__range``, ``__in``, ``__not``,
``__exists``; ``exclude()`` and ``~Q``; ``Q(...) | Q(...)``.

Case. Graph's ``eq``, ``contains()`` and ``startswith()`` ignore case, as EWS's IgnoreCase does
(``field=``, ``__iexact``, ``__icontains``, ``__istartswith``). exchangelib's ``__exact``, ``__contains``
and ``__startswith`` match case (EWS ContainmentComparison="Exact"; on the test tenant 12.11.2026
``subject__contains="COMPARE"`` finds nothing through EWS and every "[ewsgraph-compare]" message through
Graph). For those ewsgraph sends Graph the case-insensitive condition, which finds a superset, and
drops the items that do not match case here (not for the body: both search it through the content
index, ignoring case). The same for a condition Graph cannot filter at all
(``categories__contains="part of a name"``): Graph gets no condition for it, the check runs here.
Under a negation (``exclude()``, ``~Q``) such a condition is not sent to Graph either, since
"not case-insensitively" would drop items that only differ in case.

With such a check, slices and ``count()`` work on the checked items: ewsgraph pages through Graph's
result (``count()`` with only the fields the check reads) instead of using ``$skip`` and ``$count``.
Use the ``i`` lookups to keep the whole query on the server.

Search. ``filter("subject:foo")`` (exchangelib's query string, EWS QueryString in AQS) is sent as
Graph's ``$search`` (KQL). On the test tenant 12.11.2026 both found the same messages in the same
order (newest first) for words, ``subject:``, ``from:``, ``to:``, ``participants:``, ``hasattachments:``,
``importance:``, ``category:``, ``received:today``, ``AND``/``OR``/``NOT``, quotes, ``*`` and Cyrillic;
KQL also takes ``received>=2026-11-01``, ``size>1000`` and ``attachment:`` where EWS finds nothing.
Graph refuses ``$filter``, ``$orderby`` and ``$skip`` next to ``$search`` (400 SearchWithFilter,
SearchWithOrderBy, SearchWithSkip) and ignores ``$count``, so slices, ``order_by()`` and ``count()``
are done here on Graph's result, which stops at 1 000 items: a query that needs more fails instead
of being cut. As in exchangelib, a query string cannot be combined with other restrictions or
negated. Graph has no ``$search`` for events (501 SearchEvents).
"""

from __future__ import annotations

import logging
import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, replace
from typing import Any

from .._ids import path_id
from ..contracts import GraphRequest
from ..errors import DoesNotExist, ErrorItemNotFound, InvalidQuery, MultipleObjectsReturned, UnsupportedQuery
from .ir import BoolOp, Condition, OrderBy, QueryIR

log = logging.getLogger("ewsgraph.query")

PAGE_SIZE = 100
COUNT_PAGE_SIZE = 1000  # count() with a check here: ids and the checked fields only
SEARCH_LIMIT = 1000  # Graph: "A $search request returns up to 1,000 results"
CHANGE_KEY = "changeKey"  # Graph sends it only when selected; an exchangelib item always has one


def _graph_properties(model, name):
    """What $select needs for one field: several properties for a contact's phones, addresses, name.
    id comes with every item, changekey is selected anyway: only("id", "changekey") and
    values_list("id", "changekey") work as in exchangelib. A field the item reads on first access
    (only("attachments")) needs nothing more, or what brings it with the row (internetMessageHeaders)."""
    from ..items._on_access import OnAccess

    if name == "id":
        return ()
    if name == "changekey":
        return (CHANGE_KEY,)
    for klass in model.__mro__:  # attachments, text_body...: the item reads them on first access
        lazy = vars(klass).get("_READ_ON_ACCESS")
        if lazy and name in lazy:
            return lazy[name]
        on_access = vars(klass).get(name)
        if isinstance(on_access, OnAccess):
            return on_access.select
    field = model.get_field(name)
    return getattr(field, "graph_properties", None) or (field.graph_property,)
_IMPORTANCE_ORDER = {"low": 0, "normal": 1, "high": 2}  # EWS sorts importance by value
# Exchange sorts the subject without its prefix (PidTagNormalizedSubject): one to three letters, a
# colon and a space, e.g. "RE: ", "FW: ", "AW: ", "Отв: " (MAPI: "Numbers, blanks, and punctuation
# characters are not valid prefix characters"). Test tenant 12.11.2026: "FW: X" right after "X".
_SUBJECT_PREFIX = re.compile(r"[^\W\d_]{1,3}: ")
_LOOKUPS = {
    "exact", "iexact", "contains", "icontains", "startswith", "istartswith",
    "gt", "gte", "lt", "lte", "range", "in", "not", "exists",
}
_TEXT_LOOKUPS = {"exact_case", "contains", "icontains", "startswith", "istartswith"}
_TEXT_KINDS = {"str", "mailbox", "strings", "body"}


class _Constant:
    def __init__(self, name: str):
        self.name = name

    def __repr__(self) -> str:
        return self.name


TRUE = _Constant("TRUE")  # no condition for Graph
FALSE = _Constant("FALSE")  # matches nothing: no request at all (exchangelib: __in=[])


def _kind(field, value):
    """The field's value kind (SimpleField.kind: "str", "mailbox", "strings", "body", "bool", ...). A
    field spec without one is taken as text when the value is a string."""
    kind = getattr(field, "kind", None)
    if kind == "text":
        return "str"  # a contact's text: a string that reads "" as None
    if kind:
        return kind
    return "str" if isinstance(value, str) else "other"


def _text_literal(value):
    if not isinstance(value, str):
        raise InvalidQuery(f"Expected a string, not {type(value).__name__}")
    return "'" + value.replace("'", "''") + "'"


def _unsupported(feature, replacement):
    return UnsupportedQuery(
        f"{feature} is not supported by Graph queries", reason=feature, replacement=replacement
    )


def _combined_search():
    # exchangelib's words (ValueError); Graph refuses $filter next to $search as well
    return InvalidQuery(
        "A query string cannot be combined with other restrictions. Put the condition into the "
        "query string (e.g. 'subject:foo AND from:bob'), or test it on the results"
    )


def _search_limit():
    return UnsupportedQuery(
        f"Graph's $search returns at most {SEARCH_LIMIT} results and this query needs more of them, "
        "so the answer would be incomplete",
        reason=f"Graph's $search stops at {SEARCH_LIMIT} results",
        replacement="a narrower query string, or filter() with field lookups, which has no such limit",
    )


def _kql(text):
    """The $search value: the whole query in double quotes, with " and \\ escaped by a backslash."""
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _combine(op, nodes):
    nodes = tuple(
        child
        for node in nodes
        if node is not None
        for child in (node.children if isinstance(node, BoolOp) and node.op == op else (node,))
    )
    if not nodes:
        return None
    return nodes[0] if len(nodes) == 1 else BoolOp(op, nodes)


def _negate(node):
    if node is None:
        return None
    if isinstance(node, BoolOp) and node.op == "not":
        return node.children[0]
    return BoolOp("not", (node,))


def _is_sequence(value) -> bool:
    return not isinstance(value, (str, bytes)) and hasattr(value, "__iter__")


def _kwarg_node(key, value):
    field, sep, lookup = key.partition("__")
    lookup = lookup if sep else ""
    if not field or (lookup and lookup not in _LOOKUPS):
        raise InvalidQuery(f"Unknown lookup in {key!r}")
    if not lookup:
        return Condition(field, "exact", value)
    if lookup == "exact":
        return Condition(field, "exact_case", value)
    if lookup == "exists":
        if type(value) is not bool:
            raise InvalidQuery(f"{key}: exists takes True or False")
        node = Condition(field, "exists", True)
        return node if value else _negate(node)
    if lookup == "contains" and _is_sequence(value):
        # exchangelib: every value is in the list field (categories); [] matches everything
        return _combine("and", [Condition(field, "exact", v) for v in value])
    if lookup in {"range", "in"}:
        if not _is_sequence(value):
            raise InvalidQuery(f"{lookup} requires a sequence")
        value = tuple(value)
        if lookup == "range" and len(value) != 2:
            raise InvalidQuery("range requires two values")
    return Condition(field, lookup, value)


class Q:
    """Field lookups, or one query string: Q("subject:foo") (exchangelib's QueryString)."""

    def __init__(self, *args, **kwargs):
        self.search = None
        if not kwargs and len(args) == 1 and isinstance(args[0], str):
            if not args[0]:
                raise InvalidQuery("A query string cannot be empty")
            self.node, self.search = None, args[0]
            return
        nodes, searches = [], []
        for arg in args:
            if isinstance(arg, str):  # exchangelib: a query string must be the only argument
                raise TypeError(f"Non-keyword arg {arg!r} must be of type {Q}")
            if not isinstance(arg, Q):
                raise InvalidQuery("Positional arguments must be Q objects")
            nodes.append(arg.node)
            if arg.search is not None:
                searches.append(arg.search)
        for key, value in kwargs.items():
            nodes.append(_kwarg_node(key, value))
        self.node = _combine("and", nodes)
        if searches:
            if len(searches) > 1 or self.node is not None:
                raise _combined_search()
            self.search = searches[0]

    @classmethod
    def _from_node(cls, node, search=None):
        obj = cls()
        obj.node, obj.search = node, search
        return obj

    def _is_empty(self) -> bool:
        return self.node is None and self.search is None

    def _merge(self, op, other):
        if self.search is None and other.search is None:
            return self._from_node(_combine(op, (self.node, other.node)))
        if other._is_empty():
            return self
        if self._is_empty():
            return other
        raise _combined_search()

    def __and__(self, other):
        if not isinstance(other, Q):
            return NotImplemented
        return self._merge("and", other)

    def __or__(self, other):
        if not isinstance(other, Q):
            return NotImplemented
        return self._merge("or", other)

    def __invert__(self):
        """Negation (exchangelib API): items that do not match. ~Q() matches everything, as Q()."""
        if self.search is not None:
            raise InvalidQuery(
                "A query string cannot be negated (exchangelib cannot either): put NOT into it, "
                "e.g. 'compare NOT subject:invoice'"
            )
        return self._from_node(_negate(self.node))

    def __repr__(self) -> str:
        return f"Q({self.search!r})" if self.search is not None else f"Q({self.node!r})"


# --- where Graph cannot decide alone ------------------------------------------------------------


def _join(op, nodes):
    nodes = list(nodes)
    absorbing, neutral = (FALSE, TRUE) if op == "and" else (TRUE, FALSE)
    if any(n is absorbing for n in nodes):
        return absorbing
    nodes = [n for n in nodes if n is not neutral]
    if not nodes:
        return neutral
    return _combine(op, nodes)


def _flip(node):
    if node is TRUE:
        return FALSE
    if node is FALSE:
        return TRUE
    return _negate(node)


def _fold(value):
    return value.casefold() if isinstance(value, str) else value


def _address(value):
    return getattr(value, "email_address", value)


def _text_test(lookup, actual, needle) -> bool:
    """One text value against one needle, exchangelib's way (EWS Contains / IsEqualTo)."""
    if actual is None:
        return lookup == "not"
    if lookup in {"exact", "iexact"}:
        return _fold(actual) == _fold(needle)
    if lookup == "not":
        return _fold(actual) != _fold(needle)
    if lookup == "exact_case":
        return actual == needle
    if lookup == "contains":
        return needle in actual
    if lookup == "icontains":
        return _fold(needle) in _fold(actual)
    if lookup == "startswith":
        return actual.startswith(needle)
    if lookup == "istartswith":
        return _fold(actual).startswith(_fold(needle))
    if lookup == "in":
        return any(_fold(actual) == _fold(n) for n in needle)
    if lookup == "range":
        return _fold(needle[0]) <= _fold(actual) <= _fold(needle[1])
    return _ordered_test(lookup, _fold(actual), _fold(needle))


def _ordered_test(lookup, actual, needle) -> bool:
    if lookup == "not":
        return actual != needle
    if actual is None:
        return False
    if lookup in {"exact", "iexact", "exact_case"}:
        return actual == needle
    if lookup == "in":
        return actual in needle
    if lookup == "range":
        return needle[0] <= actual <= needle[1]
    return {"gt": actual > needle, "gte": actual >= needle, "lt": actual < needle, "lte": actual <= needle}[
        lookup
    ]


@dataclass(frozen=True)
class _Plan:
    """What Graph filters (server: a node, None for nothing, FALSE for no request) and what is checked
    here (check: None when Graph's result is exact)."""

    server: Any
    check: Callable[[Any], bool] | None = None
    fields: tuple[str, ...] = ()  # exchangelib field names the check reads


def _sort_key(field, item):
    """EWS's order for one field: text ignoring case, the subject without its RE:/FW: prefix,
    importance by value, None first."""
    value = getattr(item, field.name, None)
    if value is None:
        return (0,)
    if getattr(field, "kind", None) == "importance" and isinstance(value, str):
        return (1, _IMPORTANCE_ORDER.get(value.casefold(), 1))
    if not isinstance(value, str):
        return (1, value)
    if field.name == "subject":
        prefix = _SUBJECT_PREFIX.match(value)
        value = value[prefix.end():] if prefix else value
    return (1, value.casefold())


def _sorted(items, order):
    """order_by() here: a stable sort per field, last field first. Ties as EWS (test tenant
    12.11.2026): in the server's order (newest first) when the first field is descending, oldest first
    when it is ascending; e.g. order_by("datetime_received") is the exact reverse of "-datetime_received"
    for messages received in the same second, and "X" comes before "FW: X" in order_by("subject")."""
    items = list(items)  # Graph's order: newest first
    if order and not order[0][1]:
        items.reverse()
    for field, descending in reversed(order):
        items = sorted(items, key=lambda item, f=field: _sort_key(f, item), reverse=descending)
    return items


class QuerySet:
    def __init__(self, source, ir=None, *, result_format="items", flat=False):
        self.source = source
        self.ir = ir or QueryIR()
        self._format = result_format
        self._flat = flat

    def _with(self, **changes):
        return QuerySet(self.source, replace(self.ir, **changes), result_format=self._format, flat=self._flat)

    def all(self):
        return self._with()

    def filter(self, *args, **kwargs):
        q = Q(*args, **kwargs)
        if q.search is None:
            if q.node is not None and self.ir.search is not None:
                raise _combined_search()
            return self._with(where=_combine("and", (self.ir.where, q.node)))
        if self.ir.where is not None or self.ir.search is not None:
            raise _combined_search()
        if not getattr(self.source, "odata_search", True):
            name = self.source.item_model.__name__
            raise UnsupportedQuery(
                f"Graph has no $search for {name} items (HTTP 501 SearchEvents)",
                reason=f"Search queries on {name} items",
                replacement="field lookups, e.g. filter(subject__icontains='...')",
            )
        return self._with(search=q.search)

    def exclude(self, *args, **kwargs):
        """Items that do not match (exchangelib API): filter(~Q(*args, **kwargs))."""
        return self.filter(~Q(*args, **kwargs))

    def order_by(self, *fields):
        if any(not isinstance(f, str) or not f or f == "-" for f in fields):
            raise InvalidQuery("Invalid order_by field")
        return self._with(order_by=tuple(OrderBy(f.lstrip("-"), f.startswith("-")) for f in fields))

    def only(self, *fields):
        return self._with(select=tuple(fields))

    # --- bulk operations (exchangelib QuerySet API): the matching items' ids, then account.bulk_*() ---

    def _bulk_items(self, page_size):
        model, account = self.source.item_model, self.source.account
        return [model(account=account, id=item_id, changekey=changekey)
                for item_id, changekey in self.values_list("id", "changekey")]

    def delete(self, page_size=1000, chunk_size=100, **delete_kwargs):
        return self.source.account.bulk_delete(ids=self._bulk_items(page_size), chunk_size=chunk_size,
                                               **delete_kwargs)

    def send(self, page_size=1000, chunk_size=100, **send_kwargs):
        return self.source.account.bulk_send(ids=self._bulk_items(page_size), chunk_size=chunk_size,
                                             **send_kwargs)

    def copy(self, to_folder, page_size=1000, chunk_size=100, **copy_kwargs):
        return self.source.account.bulk_copy(ids=self._bulk_items(page_size), to_folder=to_folder,
                                             chunk_size=chunk_size, **copy_kwargs)

    def move(self, to_folder, page_size=1000, chunk_size=100):
        return self.source.account.bulk_move(ids=self._bulk_items(page_size), to_folder=to_folder,
                                             chunk_size=chunk_size)

    def archive(self, to_folder, page_size=1000, chunk_size=100):
        return self.source.account.bulk_archive(ids=[], to_folder=to_folder)

    def mark_as_junk(self, page_size=1000, chunk_size=1000, **mark_as_junk_kwargs):
        return self.source.account.bulk_mark_as_junk(ids=[], **mark_as_junk_kwargs)

    def values(self, *fields):
        qs = self.only(*fields)
        qs._format = "values"
        return qs

    def values_list(self, *fields, **kwargs):
        flat = kwargs.pop("flat", False)
        if kwargs:
            raise TypeError(f"Unknown arguments: {', '.join(kwargs)}")
        if flat and len(fields) != 1:
            raise InvalidQuery("flat=True requires exactly one field")
        qs = self.only(*fields)
        qs._format, qs._flat = "values_list", flat
        return qs

    def __getitem__(self, key):
        if isinstance(key, int):
            if key < 0:
                raise InvalidQuery("Negative indexes are not supported")
            try:
                return next(iter(self[key:key + 1]))
            except StopIteration:
                raise IndexError("QuerySet index out of range") from None
        if not isinstance(key, slice):
            raise InvalidQuery("QuerySet indexes must be integers or slices")
        if key.step not in (None, 1) or any(
            x is not None and (not isinstance(x, int) or x < 0) for x in (key.start, key.stop)
        ):
            raise InvalidQuery("Slices require non-negative bounds and step 1")
        start = self.ir.start + (key.start or 0)
        stop = None if key.stop is None else self.ir.start + key.stop
        if self.ir.stop is not None:
            start = min(start, self.ir.stop)
            stop = self.ir.stop if stop is None else min(stop, self.ir.stop)
        if stop is not None:
            stop = max(start, stop)
        return self._with(start=start, stop=stop)

    def _field(self, name, *, sort=False):
        f = self.source.item_model.get_field(name)
        if getattr(f, "kind", None) == "extended" and (sort or not f.filter_path):
            raise _unsupported(
                f"{'Sorting' if sort else 'Filtering'} on the extended property {name} (type "
                f"{f.prop.property_type})"
                + (": Graph cannot sort on extended properties" if sort else ": Graph filters extended "
                   "properties of type String only"),
                "read the property and test it yourself",
            )
        if not f.filter_path or (sort and not f.sortable):
            raise _unsupported(
                f"Field {name} is not {'sortable' if sort else 'filterable'}", "Choose a supported field"
            )
        return f

    # --- what Graph filters, what is checked here --------------------------------------------------

    def _translate(self, cond):
        """(Graph condition or TRUE/FALSE, exact). exact=False: Graph's condition finds a superset
        (case-insensitive, or no condition) and the item is checked here."""
        f = self._field(cond.field)
        lookup, value = cond.lookup, cond.value
        kind = _kind(f, value)
        if kind == "extended":
            if lookup == "in" and not value:
                return FALSE, True
            if f.is_flag or f.is_global_object_id:
                if lookup in {"exact", "not", "in"}:
                    return cond, True
                raise _unsupported(f"{cond.field}__{lookup} on a flag status",
                                   "exact, not or in, with 1 or 2")
            # Graph compares extended string values without case (test tenant, 15.11.2026)
            if lookup in {"exact", "iexact", "not", "in", "istartswith", "icontains"}:
                return cond, True
            if lookup in {"startswith", "contains"}:
                return replace(cond, lookup="i" + lookup), False
            if lookup == "exact_case":
                return replace(cond, lookup="exact"), False
            raise _unsupported(
                f"{cond.field}__{lookup} on an extended property",
                "exact, not, in, startswith or contains",
            )
        if lookup in _TEXT_LOOKUPS and kind not in _TEXT_KINDS:
            if lookup == "exact_case":
                return replace(cond, lookup="exact"), True
            raise InvalidQuery(
                f"{cond.field}__{lookup}: {lookup} works on text fields only (EWS: the Contains filter "
                "can only be used for string properties)"
            )
        if lookup in _TEXT_LOOKUPS - {"exact_case"} and not isinstance(value, str):
            raise InvalidQuery(f"{cond.field}__{lookup} takes a string, not {type(value).__name__}")
        if lookup == "in" and not value:
            return FALSE, True  # exchangelib: in an empty list is never true
        if kind == "body":
            if not getattr(self.source, "odata_body", True):
                raise _unsupported(
                    f"Filtering {self.source.item_model.__name__} items by body",
                    "filter on subject, then test item.body yourself",
                )
            # EWS and Graph both search the body through the content index: case-insensitive, by word
            # starts, without HTML markup (test tenant 12.11.2026: "This"/"THIS" 7 and 7, "Forwardin" 1
            # and 1, "orwardin" and "<div>" 0 and 0). So Graph's answer is exchangelib's.
            if lookup in {"contains", "icontains"}:
                return replace(cond, lookup="icontains"), True
            raise _unsupported(
                f"Filtering the body with {lookup}", "body__contains or body__icontains"
            )
        if kind == "mailbox":  # addresses ignore case; EWS finds nothing for contains/startswith here
            if lookup in {"iexact", "exact_case"}:
                return replace(cond, lookup="exact"), True
            if lookup in {"contains", "startswith"}:
                return replace(cond, lookup="i" + lookup), True
            return cond, True
        if kind == "strings":
            if lookup in {"gt", "gte", "lt", "lte", "range"}:
                raise InvalidQuery(f"{cond.field}__{lookup}: a list field has no order")
            if lookup == "iexact":
                return replace(cond, lookup="exact"), True
            if lookup == "exact_case":
                return replace(cond, lookup="exact"), False
            if lookup in {"contains", "icontains", "startswith", "istartswith"}:
                return TRUE, False  # Graph has no substring test inside categories/any()
            if lookup == "exists" and not getattr(self.source, "odata_list_exists", True):
                return TRUE, False
            if lookup == "not" and not getattr(self.source, "odata_not", True):
                return TRUE, False  # compiled as not(categories/any(...))
            return cond, True
        if lookup == "iexact":
            return replace(cond, lookup="exact"), True
        if lookup == "exact_case":
            return replace(cond, lookup="exact"), kind != "str"
        if lookup in {"contains", "startswith"}:
            return replace(cond, lookup="i" + lookup), False
        return cond, True

    def _relax(self, node, positive=True):
        """Graph's part of `node`: a superset of it where `positive`, a subset where negated, so that
        what Graph returns always contains every matching item."""
        if isinstance(node, Condition):
            server, exact = self._translate(node)
            return server if exact or positive else FALSE
        if node.op == "not":
            if not getattr(self.source, "odata_not", True):
                inequality = self._as_inequality(node.children[0])
                if inequality is None:
                    return TRUE if positive else FALSE  # checked here
                return self._relax(inequality, positive)
            return _flip(self._relax(node.children[0], not positive))
        return _join(node.op, (self._relax(child, positive) for child in node.children))

    def _as_inequality(self, node):
        """not(field = value) as field__not=value, for Graph endpoints without not() (events)."""
        if isinstance(node, Condition) and node.lookup == "exact":
            if _kind(self._field(node.field), node.value) not in {"strings", "body"}:
                return replace(node, lookup="not")
        return None

    def _exact(self, node) -> bool:
        if isinstance(node, Condition):
            return self._translate(node)[1]
        if node.op == "not" and not getattr(self.source, "odata_not", True):
            inequality = self._as_inequality(node.children[0])
            return inequality is not None and self._exact(inequality)
        return all(self._exact(child) for child in node.children)

    def _fields_of(self, node):
        if isinstance(node, Condition):
            return (node.field,)
        return tuple(name for child in node.children for name in self._fields_of(child))

    def _test(self, node, item) -> bool:
        if isinstance(node, BoolOp):
            if node.op == "not":
                return not self._test(node.children[0], item)
            results = (self._test(child, item) for child in node.children)
            return all(results) if node.op == "and" else any(results)
        kind = _kind(self._field(node.field), node.value)
        server, exact = self._translate(node)
        if exact and isinstance(server, Condition):
            node = server  # Graph decides this one: test it as Graph does (e.g. addresses ignore case)
        actual, needle, lookup = getattr(item, node.field, None), node.value, node.lookup
        if lookup == "exists":
            return actual is not None
        if kind == "strings":
            values = actual or []
            if lookup == "not":
                return not any(_text_test("exact", v, needle) for v in values)
            return any(_text_test(lookup, v, needle) for v in values)
        if kind == "mailbox":
            actual = _address(actual)
            needle = tuple(_address(n) for n in needle) if lookup in {"in", "range"} else _address(needle)
            return _text_test(lookup, actual, needle)
        if kind in {"str", "body", "importance", "freebusy", "extended"}:
            return _text_test(lookup, None if actual is None else str(actual), needle)
        return _ordered_test(lookup, actual, needle)

    def _plan(self) -> _Plan:
        where = self.ir.where
        if where is None:
            return _Plan(None)
        server = self._relax(where)
        conjuncts = list(where.children) if isinstance(where, BoolOp) and where.op == "and" else [where]
        checked = [node for node in conjuncts if not self._exact(node)]  # Graph decides the rest
        if not checked or server is FALSE:
            return _Plan(None if server is TRUE else server)
        check_node = _combine("and", checked)
        fields = tuple(dict.fromkeys(self._fields_of(check_node)))
        log.debug("Graph filters %r; checked here: %r", server, check_node)
        return _Plan(None if server is TRUE else server, lambda item: self._test(check_node, item), fields)

    # --- OData ---------------------------------------------------------------------------------------

    def _compile(self, node):
        if isinstance(node, BoolOp):
            if node.op == "not":
                return f"not({self._compile(node.children[0])})"
            return "(" + f" {node.op} ".join(self._compile(n) for n in node.children) + ")"
        f = self._field(node.field)
        path, lookup, value = f.filter_path, node.lookup, node.value
        kind = _kind(f, value)
        if kind == "strings":
            return self._compile_list(f, lookup, value)
        if kind == "extended":
            return f.condition(lookup, value)
        if kind == "task_is_complete":  # To Do has a status, not a flag: completed or not
            if lookup not in {"exact", "not"} or type(value) is not bool:
                raise InvalidQuery(f"{node.field}__{lookup}: is_complete takes exact or not with a bool")
            return f"{path} {'eq' if value == (lookup == 'exact') else 'ne'} 'completed'"
        if lookup == "exists":
            return f"{path} ne null"
        if lookup in {"range", "in"}:
            if lookup == "range":
                return f"({path} ge {f.to_odata(value[0])} and {path} le {f.to_odata(value[1])})"
            return "(" + " or ".join(f"{path} eq {f.to_odata(v)}" for v in value) + ")"
        literal = _text_literal(value) if kind == "body" else f.to_odata(value)
        if lookup == "istartswith":
            return f"startswith({path},{literal})"
        if lookup == "icontains":
            return f"contains({path},{literal})"
        operator = {"exact": "eq", "not": "ne", "gt": "gt", "gte": "ge", "lt": "lt", "lte": "le"}[lookup]
        return f"{path} {operator} {literal}"

    def _compile_list(self, f, lookup, value):
        """categories: Graph's any() lambda; checked on the test tenant 12.11.2026 (case-insensitive,
        as EWS). An "or" inside one any() is refused (ErrorInvalidUrlQueryFilter): one any() per value."""
        path = f.filter_path
        if lookup == "exists":
            return f"{path}/any()"
        if lookup == "in":
            return "(" + " or ".join(f"{path}/any(c:c eq {_text_literal(v)})" for v in value) + ")"
        has = f"{path}/any(c:c eq {_text_literal(value)})"
        return f"not({has})" if lookup == "not" else has

    def _expand(self, plan=None):
        """$expand for the registered extended properties the query reads (all of them without only())."""
        model = self.source.item_model
        expand_param = getattr(model, "expand_param", None)
        if expand_param is None:
            return None
        if self.ir.select is None:
            return expand_param()
        return expand_param(set(self.ir.select) | set(plan.fields if plan else ()))

    def _select(self, plan, *, minimal=False):
        model = self.source.item_model
        if self.ir.select is None and not minimal:
            return model.default_select()
        names = (() if minimal else self.ir.select) + plan.fields
        select = tuple(dict.fromkeys(prop for name in names for prop in _graph_properties(model, name)))
        return ("id", *select) if minimal else tuple(dict.fromkeys((*select, CHANGE_KEY)))

    def _params(self, plan=None):
        plan = plan or self._plan()
        where = plan.server
        # Only unconditional top-level conjuncts can be moved without changing meaning.
        conjuncts = (
            list(where.children)
            if isinstance(where, BoolOp) and where.op == "and"
            else ([where] if where else [])
        )
        ordered = []
        # Graph's InefficientFilter rule is for messages; events sort on any field (checked 11.11.2026)
        orderby_needs_filter = getattr(self.source, "orderby_needs_filter", True)
        for order in self.ir.order_by:
            field = self._field(order.field, sort=True)
            if where is None or not orderby_needs_filter:
                continue
            matches = [n for n in conjuncts if isinstance(n, Condition) and n.field == order.field]
            if matches:
                ordered.extend(matches)
                conjuncts = [n for n in conjuncts if n not in matches]
            elif getattr(field, "order_floor", None) is not None:
                ordered.append(f"{field.filter_path} ge {field.order_floor}")
            else:
                raise _unsupported(
                    f"Graph's InefficientFilter rule requires a condition on ordered field {order.field}",
                    f"Filter on {order.field} first",
                )
        parts = [n if isinstance(n, str) else self._compile(n) for n in ordered + conjuncts]
        params = dict(self.source.base_params)
        select = self._select(plan)
        if select:
            params["$select"] = ",".join(select)
        expand = self._expand(plan)
        if expand:
            params["$expand"] = expand
        if parts:
            params["$filter"] = " and ".join(parts)
        if self.ir.order_by:
            params["$orderby"] = ",".join(
                self._field(o.field, sort=True).filter_path + (" desc" if o.descending else " asc")
                for o in self.ir.order_by
            )
        limit = None if self.ir.stop is None else max(0, self.ir.stop - self.ir.start)
        if plan.check is not None:  # slices are cut here, after the check
            params["$top"] = str(PAGE_SIZE)
            return params, limit
        params["$top"] = str(min(limit if limit else PAGE_SIZE, 1000))
        if self.ir.start:
            params["$skip"] = str(self.ir.start)
        return params, limit

    def _request(self, params):
        return GraphRequest("GET", self.source.collection_path, params=self._allowed(params),
                            mailbox=self.source.mailbox)

    def _allowed(self, params):
        """Graph's To Do API refuses $select (400): such a source returns whole rows."""
        if getattr(self.source, "odata_select", True):
            return params
        return {key: value for key, value in params.items() if key != "$select"}

    def _checked(self, plan, params) -> Iterator[Any]:
        """The items Graph returns that pass the check, from the slice start to its stop."""
        start, stop = self.ir.start, self.ir.stop
        if stop is not None and stop <= start:
            return
        matched = 0
        for data in self.source.transport.paginate(self._request(params)):
            item = self.source.item_model.from_graph(data, account=self.source.account, folder=self.source)
            if not plan.check(item):
                continue
            if matched >= start:
                yield item
            matched += 1
            if stop is not None and matched >= stop:
                return

    def _shape(self, item):
        if self._format == "items":
            return item
        values = [getattr(item, name) for name in self.ir.select]
        if self._format == "values":
            return dict(zip(self.ir.select, values, strict=False))
        return values[0] if self._flat else tuple(values)

    # --- $search ------------------------------------------------------------------------------------

    def _search_rows(self, select, top, wanted) -> Iterator[dict]:
        """Graph's rows for the query string, up to `wanted` (None: all). Graph stops at SEARCH_LIMIT
        rows without saying whether there were more; a caller that wants more gets _search_limit()."""
        params = dict(self.source.base_params)
        if select:
            params["$select"] = ",".join(select)
        expand = self._expand()
        if expand:
            params["$expand"] = expand
        params["$search"] = _kql(self.ir.search)
        params["$top"] = str(top)
        received = 0
        for data in self.source.transport.paginate(self._request(params), limit=wanted):
            received += 1
            yield data
        if received >= SEARCH_LIMIT and (wanted is None or wanted > SEARCH_LIMIT):
            raise _search_limit()

    def _searched(self) -> Iterator[Any]:
        """The found items of the slice. Graph returns them newest first (by sent time) and cannot
        sort or skip next to $search, so order_by() and the slice start are applied here."""
        start, stop = self.ir.start, self.ir.stop
        if stop is not None and stop <= start:
            return
        if start >= SEARCH_LIMIT:
            raise _search_limit()
        order = [(self._field(o.field, sort=True), o.descending) for o in self.ir.order_by]
        model, account = self.source.item_model, self.source.account
        if order:  # every match first: Graph's 1 000 at most
            select = self._select(_Plan(None, fields=tuple(o.field for o in self.ir.order_by)))
            rows = self._search_rows(select, PAGE_SIZE, None)
            items = [model.from_graph(data, account=account, folder=self.source) for data in rows]
            yield from _sorted(items, order)[start:stop]
            return
        top = PAGE_SIZE if stop is None else min(stop, SEARCH_LIMIT)
        for n, data in enumerate(self._search_rows(self._select(_Plan(None)), top, stop)):
            if n >= start:
                yield model.from_graph(data, account=account, folder=self.source)

    def __iter__(self):
        from ..items._on_access import grouped

        for item in grouped(self._items()):
            yield self._shape(item)

    def _items(self):
        """The items, before values()/values_list() shape them."""
        if self.ir.search is not None:
            for item in self._searched():
                yield item
            return
        plan = self._plan()
        if plan.server is FALSE:
            return
        params, limit = self._params(plan)
        if limit == 0:
            return
        if plan.check is not None:
            for item in self._checked(plan, params):
                yield item
            return
        for data in self.source.transport.paginate(self._request(params), limit=limit):
            item = self.source.item_model.from_graph(data, account=self.source.account, folder=self.source)
            yield item

    def get(self, *args, **kwargs):
        if "id" in kwargs:
            if args or set(kwargs) - {"id", "changekey"}:
                raise InvalidQuery("id cannot be combined with other lookups")
            item_id = kwargs["id"]
            if not isinstance(item_id, str) or not item_id:
                raise InvalidQuery("id must be a non-empty string")
            model = self.source.item_model
            select = (model.default_select() if self.ir.select is None else
                      tuple(dict.fromkeys((*(prop for name in self.ir.select
                                             for prop in _graph_properties(model, name)), CHANGE_KEY))))
            params = {"$select": ",".join(select)} if select else {}
            expand = self._expand()
            if expand:
                params["$expand"] = expand
            request = GraphRequest("GET", f"{self.source.collection_path}/{path_id(item_id)}",
                                   params=self._allowed(params), mailbox=self.source.mailbox)
            try:
                response = self.source.transport.send(request)
            except ErrorItemNotFound as exc:
                raise DoesNotExist() from exc
            return model.from_graph(response.json or {}, account=self.source.account, folder=self.source)
        qs = self.filter(*args, **kwargs)[:2]
        items = list(qs)
        if not items:
            raise DoesNotExist()
        if len(items) > 1:
            raise MultipleObjectsReturned()
        return items[0]

    def count(self, page_size=1000):
        if self.ir.search is not None:  # Graph ignores $count next to $search: count the ids
            start, stop = self.ir.start, self.ir.stop
            if stop is not None and stop <= start:
                return 0
            if start >= SEARCH_LIMIT:
                raise _search_limit()
            found = sum(1 for _ in self._search_rows(("id",), SEARCH_LIMIT, stop))
            return max(0, found - start)
        qs = self._with(order_by=())
        plan = qs._plan()
        if plan.server is FALSE:
            return 0
        params, limit = qs._params(plan)
        if limit == 0:
            return 0
        if not getattr(self.source, "odata_count", True):  # Graph's To Do API has no @odata.count
            return sum(1 for _ in qs._items())
        if plan.check is not None:  # count the checked items: ids and the checked fields only
            select = qs._select(plan, minimal=True)
            params["$select"] = ",".join(select)
            heavy = any(getattr(qs._field(name), "kind", None) == "body" for name in plan.fields)
            params["$top"] = str(PAGE_SIZE if heavy else COUNT_PAGE_SIZE)
            return sum(1 for _ in qs._checked(plan, params))
        params.pop("$orderby", None)
        params.pop("$skip", None)
        params["$top"] = "1"
        params["$select"] = "id"
        params["$count"] = "true"
        response = self.source.transport.send(self._request(params))
        body = response.json or {}
        if "@odata.count" not in body:
            raise InvalidQuery("Graph response did not contain @odata.count")
        count = max(0, int(body["@odata.count"]) - self.ir.start)
        return min(count, limit) if limit is not None else count

    def exists(self):
        qs = self[:1]
        qs._format = "items"
        return next(iter(qs), None) is not None


__all__ = ["Q", "QuerySet"]
