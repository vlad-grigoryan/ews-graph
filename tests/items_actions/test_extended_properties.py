"""ExtendedProperty and Item.register() on Graph's singleValueExtendedProperties /
multiValueExtendedProperties. Offline (MockTransport); reading checked against EWS and writing on the
test tenant, 15.11.2026."""

import base64
import datetime as dt
from decimal import Decimal

import pytest

from ewsgraph import EWSDateTime, ExtendedProperty
from ewsgraph.errors import UnsupportedFeature, UnsupportedQuery
from ewsgraph.extended_properties import Flag
from ewsgraph.fields import UTC
from ewsgraph.items import CalendarItem, Item, Message
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account


class SourceId(ExtendedProperty):  # rmaugusto/exchange-migration's
    distinguished_property_set_id = "PublicStrings"
    property_name = "source_id"
    property_type = "String"


class GlobalObjectId(ExtendedProperty):  # a Home Assistant integration's
    distinguished_property_set_id = "Meeting"
    property_id = 3
    property_type = "Binary"


class Tags(ExtendedProperty):
    property_set_id = "12345678-1234-1234-1234-123456781234"
    property_name = "Tags"
    property_type = "StringArray"


SOURCE = "String {00020329-0000-0000-c000-000000000046} Name source_id"


@pytest.fixture
def registered():
    pairs = [
        (Message, "flag", Flag),
        (Message, "source_id", SourceId),
        (Message, "tags", Tags),
        (CalendarItem, "global_object_id", GlobalObjectId),
    ]
    for cls, name, prop in pairs:
        cls.register(name, prop)
    yield
    for cls, name, _ in pairs:
        cls.deregister(name)


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_graph_ids_and_values():
    assert Flag.graph_id() == "Integer 0x1090"
    assert SourceId.graph_id() == SOURCE
    assert GlobalObjectId.graph_id() == "Binary {6ed8da90-450b-101b-98da-00aa003f1305} Id 0x3"
    assert Tags.graph_collection() == "multiValueExtendedProperties"
    assert GlobalObjectId.graph_key() == GlobalObjectId.graph_key.__func__(GlobalObjectId)  # stable
    from ewsgraph.extended_properties import _key

    assert _key("Binary {6ED8DA90-450B-101B-98DA-00AA003F1305} Id 0x0003") == GlobalObjectId.graph_key()
    assert _key("Integer 0x01090") == Flag.graph_key()  # Graph answers without leading zeros
    assert Flag.value_from_graph("2") == 2 and Flag.value_to_graph(2) == "2"
    assert GlobalObjectId.value_from_graph(base64.b64encode(b"\x04\x00").decode()) == b"\x04\x00"
    assert SourceId.value_from_graph("") == ""  # a String property that is there but empty, as exchangelib

    class When(ExtendedProperty):
        property_tag = 0x0E06
        property_type = "SystemTime"

    class Size(ExtendedProperty):
        property_tag = 0x0E08
        property_type = "Double"

    class Read(ExtendedProperty):
        property_tag = 0x0E69
        property_type = "Boolean"

    when = EWSDateTime(2026, 11, 14, 7, 12, 32, tzinfo=UTC)
    assert When.value_from_graph("2026-11-14T07:12:32Z") == when
    assert When.value_to_graph(when.astimezone(dt.timezone(dt.timedelta(hours=4)))) == "2026-11-14T07:12:32Z"
    assert Size.value_from_graph("1.5") == Decimal("1.5") and Read.value_to_graph(True) == "true"
    assert Tags.value_to_graph(["a", "b"]) == ["a", "b"]


def test_exchangelibs_checks():
    class Both(ExtendedProperty):
        property_tag = 0x1090
        property_name = "x"
        property_type = "Integer"

    class Reserved(ExtendedProperty):
        property_tag = 0x8001
        property_type = "Integer"

    class Odd(ExtendedProperty):
        property_tag = 0x1090
        property_type = "Integer64"

    for cls in (Both, Reserved, Odd):
        with pytest.raises(ValueError):
            Message.register("x", cls)
    with pytest.raises(TypeError):
        Message.register("x", str)
    with pytest.raises(ValueError, match="already registered"):
        Message.register("subject", Flag)
    with pytest.raises(TypeError):
        Flag.value_to_graph("2")  # an int is needed, as exchangelib checks
    with pytest.raises(TypeError):
        Tags.value_to_graph("a")


def test_registered_on_item_reaches_every_item_class():
    Item.register("flag_everywhere", Flag)
    try:
        assert Message.get_field("flag_everywhere").prop is Flag
        assert CalendarItem.get_field("flag_everywhere").prop is Flag
    finally:
        Item.deregister("flag_everywhere")


def test_read_with_the_items(account, transport, registered):
    transport.add(
        {
            "value": [
                {
                    "id": "M1",
                    "changeKey": "ck",
                    "subject": "x",
                    "singleValueExtendedProperties": [
                        {"id": "Integer 0x1090", "value": "2"},
                        {"id": SOURCE.replace("c000", "C000"), "value": "abc"},
                    ],
                    "multiValueExtendedProperties": [
                        {
                            "id": "StringArray {12345678-1234-1234-1234-123456781234} Name Tags",
                            "value": ["a", "b"],
                        }
                    ],
                },
                {"id": "M2", "changeKey": "ck", "subject": "y"},
            ]
        }
    )
    first, second = account.inbox.all()
    assert (first.flag, first.source_id, first.tags) == (2, "abc", ["a", "b"])
    assert (second.flag, second.source_id, second.tags) == (None, None, None)
    expand = transport.requests[0].params["$expand"]
    assert expand == (
        "singleValueExtendedProperties($filter=id eq 'Integer 0x1090' or id eq "
        f"'{SOURCE}'),multiValueExtendedProperties($filter=id eq "
        "'StringArray {12345678-1234-1234-1234-123456781234} Name Tags')"
    )
    transport.add({"value": []}).add({"value": []})
    list(account.inbox.all().only("subject"))
    list(account.inbox.all().only("subject", "flag"))
    assert "$expand" not in transport.requests[1].params
    assert (
        transport.requests[2].params["$expand"]
        == "singleValueExtendedProperties($filter=id eq 'Integer 0x1090')"
    )


def test_written_on_save(account, transport, registered):
    msg = Message(account=account, folder=account.drafts, subject="x", flag=2, source_id="src-1")
    transport.add({"id": "M1", "changeKey": "ck1"})
    msg.save()
    assert transport.requests[0].json["singleValueExtendedProperties"] == [
        {"id": "Integer 0x1090", "value": "2"},
        {"id": SOURCE, "value": "src-1"},
    ]
    msg.flag = 1
    transport.add({"id": "M1", "changeKey": "ck2"})
    msg.save()
    patch = transport.requests[1]
    assert patch.method == "PATCH" and patch.json == {
        "singleValueExtendedProperties": [{"id": "Integer 0x1090", "value": "1"}]
    }
    msg.flag = None
    with pytest.raises(UnsupportedFeature, match="cannot delete"):
        msg.save()
    assert len(transport.requests) == 2


def test_filters_on_string_properties_only(account, transport, registered):
    transport.add({"value": []})
    list(account.inbox.filter(source_id="src-1"))
    assert transport.requests[0].params["$filter"] == (
        f"singleValueExtendedProperties/Any(ep: ep/id eq '{SOURCE}' and ep/value eq 'src-1')"
    )
    transport.add(
        {
            "value": [
                {"id": "M1", "singleValueExtendedProperties": [{"id": SOURCE, "value": "Src-1"}]},
                {"id": "M2", "singleValueExtendedProperties": [{"id": SOURCE, "value": "src-2"}]},
            ]
        }
    )
    found = list(account.inbox.filter(source_id__startswith="src"))  # Graph ignores case, this does not
    assert [m.id for m in found] == ["M2"]
    assert "startswith(ep/value, 'src')" in transport.requests[1].params["$filter"]
    for query in (
        lambda: account.inbox.filter(tags="x"),  # StringArray: Graph filters String only
        lambda: account.inbox.all().order_by("source_id"),
        lambda: account.inbox.filter(source_id__gt="a"),
    ):
        with pytest.raises(UnsupportedQuery):
            list(query())
    assert len(transport.requests) == 2


def test_refresh_and_get_read_them_too(account, transport, registered):
    transport.add(
        {
            "id": "E1",
            "subject": "x",
            "singleValueExtendedProperties": [
                {"id": "Binary {6ed8da90-450b-101b-98da-00aa003f1305} Id 0x3", "value": "BAAA"}
            ],
        }
    )
    event = account.calendar.get(id="E1")
    assert event.global_object_id == base64.b64decode("BAAA")
    assert transport.requests[0].params["$expand"] == (
        "singleValueExtendedProperties($filter=id eq 'Binary {6ed8da90-450b-101b-98da-00aa003f1305} Id 0x3')"
    )
    msg = Message(account=account, folder=account.inbox, id="M1", changekey="ck")
    transport.add(
        {
            "id": "M1",
            "changeKey": "ck",
            "singleValueExtendedProperties": [{"id": "Integer 0x1090", "value": "2"}],
        }
    )
    msg.refresh()
    assert msg.flag == 2 and "$expand" in transport.requests[1].params
    assert transport.requests[1].path == f"/users/{MAILBOX}/messages/M1"


def test_a_messages_flag_status_filters_through_graphs_flag(account, transport, registered):
    transport.add({"value": []}).add({"value": []}).add({"value": []})
    list(account.inbox.filter(flag=2))
    list(account.inbox.exclude(flag=2))
    list(account.inbox.filter(flag__in=[1, 2]))
    assert [r.params["$filter"] for r in transport.requests] == [
        "flag/flagStatus eq 'flagged'",
        "not(flag/flagStatus eq 'flagged')",
        "(flag/flagStatus eq 'complete' or flag/flagStatus eq 'flagged')",
    ]
    with pytest.raises(Exception, match=r"1 \(completed\) or 2"):
        list(account.inbox.filter(flag=0))


def test_an_events_global_object_id_filters_through_ical_uid(account, transport, registered):
    goid = bytes.fromhex("040000008200E00074C5B7101A82E00800000000")
    transport.add({"value": []}).add({"value": []})
    list(account.calendar.filter(global_object_id=goid))
    list(account.calendar.filter(global_object_id__in=[goid, goid]))
    assert transport.requests[0].params["$filter"] == "iCalUId eq '040000008200E00074C5B7101A82E00800000000'"
    assert transport.requests[1].params["$filter"].count("iCalUId eq") == 2
    with pytest.raises(Exception, match="bytes"):
        list(account.calendar.filter(global_object_id="hex"))
