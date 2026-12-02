import datetime as dt
from zoneinfo import ZoneInfo

import pytest

from ewsgraph.errors import InvalidField, InvalidQuery, UnsupportedField
from ewsgraph.fields import UTC, Attendee, Body, EWSDateTime, HTMLBody, Mailbox
from ewsgraph.items import CalendarItem, Message


def test_message_graph_roundtrip():
    data = {
        "id": "abc",
        "changeKey": "ck",
        "subject": "hello",
        "body": {"contentType": "html", "content": "<b>Hello</b>"},
        "from": {"emailAddress": {"address": "author@example.com", "name": "Author"}},
        "sender": {"emailAddress": {"address": "sender@example.com"}},
        "toRecipients": [{"emailAddress": {"address": "a@example.com"}}],
        "receivedDateTime": "2026-01-01T10:00:00Z",
        "isRead": False,
        "importance": "high",
    }
    msg = Message.from_graph(data)
    assert (msg.id, msg.changekey, msg.author.email_address, msg.sender.email_address) == (
        "abc",
        "ck",
        "author@example.com",
        "sender@example.com",
    )
    assert isinstance(msg.body, HTMLBody)
    assert msg.datetime_received == dt.datetime(2026, 1, 1, 10, tzinfo=UTC)
    assert msg.to_graph(["body", "author", "to_recipients", "importance"]) == {
        "body": data["body"],
        "from": data["from"],
        "toRecipients": data["toRecipients"],
        "importance": "high",
    }
    assert (
        Message(to_recipients=["a@example.com"], body=Body("hi")).to_graph()["toRecipients"]
        == data["toRecipients"]
    )


EMPTY_MESSAGE = {
    "id": "m1",
    "body": {"contentType": "text", "content": ""},
    "categories": [],
    "toRecipients": [],
    "ccRecipients": [],
    "bccRecipients": [],
    "replyTo": [],
}


def test_empty_lists_and_an_empty_body_read_as_none_like_exchangelib():
    # Found on a real tenant (11.11.2026): exchangelib gives None where Graph sends [] or "",
    # and scripts check `if msg.cc_recipients is None`.
    msg = Message.from_graph(EMPTY_MESSAGE)
    for name in ("body", "categories", "to_recipients", "cc_recipients", "bcc_recipients", "reply_to"):
        assert getattr(msg, name) is None, name
    assert Message.from_graph({"body": {"contentType": "html", "content": ""}}).body is None
    event = CalendarItem.from_graph({"id": "e1", "categories": [], "attendees": []})
    assert (event.categories, event.required_attendees, event.optional_attendees) == (None, None, None)


def test_values_that_are_there_stay():
    msg = Message.from_graph(dict(
        EMPTY_MESSAGE,
        body={"contentType": "text", "content": " "},
        categories=["Blue category"],
        ccRecipients=[{"emailAddress": {"address": "cc@example.com"}}],
    ))
    assert msg.body == Body(" ") and msg.categories == ["Blue category"]
    assert [m.email_address for m in msg.cc_recipients] == ["cc@example.com"]


def test_an_unchanged_empty_message_saves_nothing():
    msg = Message.from_graph(EMPTY_MESSAGE)
    msg._account = lambda: pytest.fail("no request expected")
    msg._update_draft(None)


def test_calendar_timezones_and_attendees():
    data = {
        "start": {"dateTime": "2026-07-01T09:00:00.0000000", "timeZone": "Pacific Standard Time"},
        "end": {"dateTime": "2026-07-01T10:00:00", "timeZone": "Pacific Standard Time"},
        "attendees": [
            {"type": "required", "emailAddress": {"address": "a@example.com"}},
            {"type": "optional", "emailAddress": {"address": "b@example.com"}},
        ],
        "location": {"displayName": "Room"},
        "showAs": "oof",
    }
    item = CalendarItem.from_graph(data)
    assert item.start.utcoffset() == dt.timedelta(hours=-7)
    assert item.required_attendees[0].mailbox.email_address == "a@example.com"
    out = item.to_graph()
    assert out["start"]["timeZone"] == "America/Los_Angeles"
    assert out["attendees"] == data["attendees"]
    assert out["location"] == data["location"] and out["showAs"] == "oof"
    item.start = dt.datetime(2026, 1, 1)
    with pytest.raises(ValueError):
        item.to_graph(["start"])
    item.start = dt.datetime(2026, 1, 1, tzinfo=ZoneInfo("Europe/Paris"))
    assert item.to_graph(["start"])["start"]["timeZone"] == "Europe/Paris"
    assert CalendarItem(required_attendees=[Attendee(Mailbox(email_address="a@example.com"))]).to_graph()


def test_odata_and_errors():
    assert Message.get_field("subject").to_odata("O'Brien") == "'O''Brien'"
    assert Message.get_field("importance").to_odata("High") == "'high'"
    assert Message.get_field("is_read").to_odata(False) == "false"
    field = Message.get_field("datetime_received")
    assert (
        field.to_odata(dt.datetime(2026, 1, 1, 1, tzinfo=ZoneInfo("Europe/Paris"))) == "2026-01-01T00:00:00Z"
    )
    with pytest.raises(InvalidQuery):
        field.to_odata(dt.datetime(2026, 1, 1))
    with pytest.raises(UnsupportedField):
        Message.get_field("mime_content")
    with pytest.raises(InvalidField):
        Message.get_field("not_a_field")
    assert EWSDateTime.from_string("2026-01-01T00:00:00Z").ewsformat() == "2026-01-01T00:00:00Z"


@pytest.mark.parametrize("zone", ["America/New_York", "Asia/Yerevan", "Europe/London", "UTC"])
def test_localzone_from_environment_and_symlink(monkeypatch, zone):
    from pathlib import Path

    from ewsgraph.fields import EWSTimeZone

    monkeypatch.setenv("TZ", zone)
    assert EWSTimeZone.localzone().key == zone
    monkeypatch.delenv("TZ")
    monkeypatch.setattr(Path, "is_symlink", lambda self: True)
    monkeypatch.setattr(Path, "resolve", lambda self: Path("/usr/share/zoneinfo") / zone)
    assert EWSTimeZone.localzone().key == zone
    if zone == "Europe/London":
        assert dt.datetime(2026, 7, 1, tzinfo=EWSTimeZone.localzone()).utcoffset() == dt.timedelta(hours=1)


def test_localzone_failure_is_explicit(monkeypatch):
    import sys
    from pathlib import Path

    from ewsgraph.fields import EWSTimeZone

    monkeypatch.delenv("TZ", raising=False)
    monkeypatch.setattr(Path, "is_symlink", lambda self: False)
    monkeypatch.setitem(sys.modules, "tzlocal", None)
    with pytest.raises(ValueError, match="local IANA timezone"):
        EWSTimeZone.localzone()
    monkeypatch.setenv("TZ", "invalid/timezone")
    with pytest.raises(ValueError, match="TZ="):
        EWSTimeZone.localzone()


def test_localzone_from_optional_tzlocal(monkeypatch):
    import sys
    from pathlib import Path
    from types import SimpleNamespace

    from ewsgraph.fields import EWSTimeZone

    monkeypatch.delenv("TZ", raising=False)
    monkeypatch.setattr(Path, "is_symlink", lambda self: False)
    monkeypatch.setitem(sys.modules, "tzlocal", SimpleNamespace(get_localzone_name=lambda: "Asia/Yerevan"))
    assert EWSTimeZone.localzone().key == "Asia/Yerevan"


@pytest.mark.parametrize("name,path", [("author", "from"), ("sender", "sender")])
def test_mailbox_filter(name, path):
    field = Message.get_field(name)
    assert field.filter_path == f"{path}/emailAddress/address"
    assert not field.sortable
    assert field.to_odata("o'brien@example.com") == "'o''brien@example.com'"
    assert field.to_odata(Mailbox(email_address="o'brien@example.com")) == "'o''brien@example.com'"
    with pytest.raises(InvalidQuery):
        field.to_odata(Mailbox())


@pytest.mark.parametrize("model,names", [
    (Message, ("datetime_received", "datetime_created", "last_modified_time")),
    (CalendarItem, ("datetime_created", "last_modified_time")),
])
def test_datetime_order_metadata(model, names):
    for name in names:
        field = model.get_field(name)
        assert field.order_floor == "1601-01-01T00:00:00Z"
        assert field.filter_path == field.graph_property
        assert field.sortable
    assert model.get_field("subject").order_floor is None


def test_seven_digit_graph_datetime_parsers():
    msg = Message.from_graph({"receivedDateTime": "2026-11-10T09:00:00.1234567Z"})
    assert msg.datetime_received.microsecond == 123456
    assert EWSDateTime.from_string("2026-11-10T09:00:00.1234567+01:00").hour == 8
    item = CalendarItem.from_graph({
        "start": {"dateTime": "2026-11-10T09:00:00.1234567", "timeZone": "UTC"},
        "end": {"dateTime": "2026-11-10T10:00:00.0000000Z", "timeZone": "UTC"},
    })
    assert item.start.microsecond == 123456
    assert item.to_graph(["start", "end"])["start"]["dateTime"] == "2026-11-10T09:00:00.123456"


@pytest.mark.parametrize("selected,other", [
    ("required_attendees", "optional_attendees"), ("optional_attendees", "required_attendees")
])
def test_existing_attendee_update_preserves_other_type(selected, other):
    data = {"id": "event", "attendees": [
        {"type": "required", "emailAddress": {"address": "r@example.com"}},
        {"type": "optional", "emailAddress": {"address": "o@example.com"}},
    ]}
    item = CalendarItem.from_graph(data)
    out = item.to_graph([selected])["attendees"]
    assert sorted(out, key=lambda v: v["type"]) == sorted(data["attendees"], key=lambda v: v["type"])
    # read without attendees (e.g. .only("subject")): the other kind is unknown, so no update
    item = CalendarItem.from_graph({"id": "event", "subject": "Planning"})
    setattr(item, selected, ["new@example.com"])
    with pytest.raises(ValueError, match=other + ".*not loaded"):
        item.to_graph([selected])
    with pytest.raises(ValueError, match=other + ".*not loaded"):
        item.to_graph()
    assert CalendarItem(**{selected: ["new@example.com"]}).to_graph([selected])["attendees"]


@pytest.mark.parametrize("selected,other", [
    ("required_attendees", "optional_attendees"), ("optional_attendees", "required_attendees")
])
def test_a_loaded_attendee_kind_without_anyone_is_none_and_can_be_updated(selected, other):
    kind = selected.removesuffix("_attendees")
    data = {"id": "event", "attendees": [{"type": kind, "emailAddress": {"address": "a@example.com"}}]}
    item = CalendarItem.from_graph(data)
    assert getattr(item, other) is None  # exchangelib: None, not []
    setattr(item, selected, ["b@example.com"])
    for out in (item.to_graph([selected]), item.to_graph([other]), item.to_graph()):
        assert out["attendees"] == [{"emailAddress": {"address": "b@example.com"}, "type": kind}]
    # None on a loaded kind clears it, as exchangelib does
    setattr(item, selected, None)
    assert item.to_graph([selected])["attendees"] == []


@pytest.mark.parametrize("model, mapping", [
    (Message, {"unique_body": "uniqueBody",  # parent_folder_id is mapped since 15.11
               "headers": "internetMessageHeaders", "is_read_receipt_requested": "isReadReceiptRequested",
               "is_delivery_receipt_requested": "isDeliveryReceiptRequested",
               "conversation_index": "conversationIndex"}),
    (CalendarItem, {"attachments": "attachments"}),  # uid, sensitivity, is_online_meeting: mapped since 15.11
])
def test_unmapped_graph_properties_are_identified(model, mapping):
    for name, graph in mapping.items():
        with pytest.raises(UnsupportedField) as exc:
            model.get_field(name)
        assert exc.value.graph_property == graph
        assert graph in str(exc.value)
        assert "no Microsoft Graph equivalent" not in str(exc.value)
