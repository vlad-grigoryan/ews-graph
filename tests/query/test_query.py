from datetime import datetime, timezone
from types import SimpleNamespace

import pytest

from ewsgraph.errors import (
    DoesNotExist,
    ErrorItemNotFound,
    InvalidQuery,
    MultipleObjectsReturned,
    UnsupportedQuery,
)
from ewsgraph.query import Q, QuerySet
from ewsgraph.testing import MockTransport


class Field:
    def __init__(self, name, *, filterable=True, sortable=True):
        self.name = self.graph_property = name
        self.filter_path = name if filterable else None
        self.sortable = sortable
        self.order_floor = None

    def to_odata(self, value):
        if isinstance(value, bool):
            return str(value).lower()
        if isinstance(value, datetime):
            return value.isoformat().replace("+00:00", "Z")
        if isinstance(value, str):
            return "'" + value.replace("'", "''") + "'"
        if isinstance(value, int):
            return str(value)
        raise InvalidQuery("bad value")


class Item:
    fields = {name: Field(name) for name in ("subject", "number", "datetime_received")}
    fields["datetime_received"].order_floor = "1601-01-01T00:00:00Z"
    fields["unsortable"] = Field("unsortable", sortable=False)
    fields["unfilterable"] = Field("unfilterable", filterable=False)

    @classmethod
    def get_field(cls, name):
        return cls.fields[name]

    @classmethod
    def default_select(cls):
        return ("subject", "number")

    @classmethod
    def from_graph(cls, data, *, account=None, folder=None):
        return SimpleNamespace(**data)


@pytest.fixture
def source():
    return SimpleNamespace(
        item_model=Item,
        transport=MockTransport(),
        account=None,
        mailbox="a",
        collection_path="/messages",
        base_params={"base": "yes"},
    )


def test_boolean_compilation_and_immutability(source):
    original = QuerySet(source)
    qs = original.filter(Q(subject__startswith="O'Brien") | Q(number__in=[1, 2]))
    source.transport.add({"value": []})
    assert list(qs) == []
    p = source.transport.requests[0].params
    assert p["$filter"] == "(startswith(subject,'O''Brien') or (number eq 1 or number eq 2))"
    assert p["base"] == "yes"
    assert original.ir.where is None


def test_order_range_and_slice_pagination(source):
    source.transport.add({"value": [{"number": 1}], "@odata.nextLink": "https://next/?$skip=999"})
    source.transport.add({"value": [{"number": 2}]})
    qs = QuerySet(source).filter(number__range=(1, 4)).order_by("-number")[2:4]
    assert [x.number for x in qs] == [1, 2]
    assert source.transport.requests[0].params["$filter"] == "(number ge 1 and number le 4)"
    assert source.transport.requests[0].params["$skip"] == "2"
    assert source.transport.requests[1].path == "https://next/?$skip=999"
    assert not source.transport.requests[1].params


def test_walking_skeleton_date_filter(source):
    source.transport.add({"value": []})
    list(QuerySet(source).filter(subject="x").order_by("-datetime_received")[:20])
    assert source.transport.requests[0].params["$filter"] == (
        "datetime_received ge 1601-01-01T00:00:00Z and subject eq 'x'"
    )


@pytest.mark.parametrize(
    "action",
    [
        lambda q: list(q.filter(unfilterable="a")),
        lambda q: list(q.order_by("unsortable")),
    ],
)
def test_unsupported_before_request(source, action):
    with pytest.raises(UnsupportedQuery) as exc:
        action(QuerySet(source))
    assert exc.value.reason and exc.value.replacement
    assert not source.transport.requests


def test_invalid_and_empty_slice(source):
    with pytest.raises(InvalidQuery):
        QuerySet(source).filter(subject__wat="x")
    assert list(QuerySet(source)[2:2]) == []
    assert not source.transport.requests


def test_values_get_count_exists(source):
    source.transport.add({"value": [{"subject": "one"}]})
    assert list(QuerySet(source).values_list("subject", flat=True)) == ["one"]
    source.transport.add({"value": []})
    with pytest.raises(DoesNotExist):
        QuerySet(source).get()
    source.transport.add({"value": [{"subject": "a"}, {"subject": "b"}]})
    with pytest.raises(MultipleObjectsReturned):
        QuerySet(source).get()
    source.transport.add({"@odata.count": 8, "value": []})
    assert QuerySet(source)[2:5].count() == 3
    source.transport.add({"value": [{"subject": "x"}]})
    assert QuerySet(source).exists()
    assert source.transport.requests[-1].params["$top"] == "1"


def test_datetime_conversion(source):
    source.transport.add({"value": []})
    list(QuerySet(source).filter(datetime_received__gte=datetime(2025, 1, 1, tzinfo=timezone.utc)))
    assert source.transport.requests[0].params["$filter"].endswith("2025-01-01T00:00:00Z")


def test_indexing_and_nested_slice(source):
    source.transport.add({"value": [{"number": 7}]})
    assert QuerySet(source)[3:8][1].number == 7
    assert source.transport.requests[-1].params["$skip"] == "4"
    assert source.transport.requests[-1].params["$top"] == "1"
    source.transport.add({"value": []})
    with pytest.raises(IndexError):
        QuerySet(source)[0]
    with pytest.raises(IndexError):
        QuerySet(source)[1:1][0]
    with pytest.raises(InvalidQuery, match="Negative"):
        QuerySet(source)[-1]


def test_ordering_without_filter_and_filtered_rules(source):
    source.transport.add({"value": []})
    list(QuerySet(source).order_by("subject"))
    assert "$filter" not in source.transport.requests[-1].params
    assert source.transport.requests[-1].params["$orderby"] == "subject asc"
    source.transport.add({"value": []})
    list(QuerySet(source).filter(subject="a", number__gte=1, number__lte=3).order_by("number"))
    assert source.transport.requests[-1].params["$filter"] == (
        "number ge 1 and number le 3 and subject eq 'a'"
    )
    with pytest.raises(UnsupportedQuery, match="InefficientFilter") as exc:
        list(QuerySet(source).filter(number=1).order_by("subject"))
    assert "InefficientFilter" in exc.value.reason
    with pytest.raises(UnsupportedQuery):
        list(QuerySet(source).filter(Q(subject="a") | Q(number=1)).order_by("subject"))


def test_count_ignores_order_skip_and_select(source):
    source.transport.add({"@odata.count": 8, "value": []})
    qs = QuerySet(source).filter(number=1).order_by("subject").only("subject")[2:5]
    assert qs.count() == 3
    params = source.transport.requests[-1].params
    assert params["$filter"] == "number eq 1"
    assert params["$top"] == "1" and params["$select"] == "id"
    assert params["$count"] == "true"
    assert "$orderby" not in params and "$skip" not in params
    assert QuerySet(source)[2:2].count() == 0


def test_get_id_direct_and_not_found(source):
    source.transport.add({"id": "a/b", "changeKey": "ck", "subject": "x"})
    item = QuerySet(source).only("subject").get(id="a/b", changekey=None)
    assert item.id == "a/b" and item.changeKey == "ck"
    request = source.transport.requests[-1]
    assert request.path == "/messages/a-b" and request.params == {"$select": "subject,changeKey"}
    source.transport.add({"id": "other"})
    QuerySet(source).get(id="other")
    assert source.transport.requests[-1].params == {"$select": "subject,number"}
    with pytest.raises(InvalidQuery):
        QuerySet(source).get(id="x", subject="x")
    with pytest.raises(InvalidQuery):
        QuerySet(source).get(Q(subject="x"), id="x")
    class MissingTransport:
        def send(self, request):
            raise ErrorItemNotFound("missing", status=404)
    source.transport = MissingTransport()
    with pytest.raises(DoesNotExist):
        QuerySet(source).get(id="missing")
