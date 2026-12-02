"""Normalisation of exchangelib and ewsgraph values (tools/compare_ews/normalize.py). Offline."""

import datetime as dt
from zoneinfo import ZoneInfo

import pytest
from compare_fakes import ELMailbox, FakeMessage
from tools.compare_ews.normalize import (
    UNSUPPORTED,
    address,
    is_mail_folder_class,
    normalise_field,
    normalise_folders,
    normalise_items,
    plain,
    read_field,
    utc_seconds,
)

from ewsgraph import Body, EWSDateTime, HTMLBody, Mailbox
from ewsgraph.errors import UnsupportedField
from ewsgraph.fields import UTC

# --- time zones --------------------------------------------------------------------------------


def test_aware_datetimes_in_any_zone_become_utc_seconds():
    berlin = dt.datetime(2026, 11, 9, 13, 0, 5, tzinfo=ZoneInfo("Europe/Berlin"))
    india = dt.datetime(2026, 11, 9, 17, 30, 5, tzinfo=dt.timezone(dt.timedelta(hours=5, minutes=30)))
    graph = EWSDateTime.from_string("2026-11-09T12:00:05Z")
    assert utc_seconds(berlin) == utc_seconds(india) == utc_seconds(graph) == "2026-11-09T12:00:05Z"


def test_summer_time_offset_is_applied():
    summer = dt.datetime(2026, 7, 1, 14, 0, 0, tzinfo=ZoneInfo("Europe/Berlin"))  # CEST, UTC+2
    assert utc_seconds(summer) == "2026-07-01T12:00:00Z"


def test_fractions_are_truncated_not_rounded():
    value = dt.datetime(2026, 11, 9, 23, 59, 59, 999999, tzinfo=dt.timezone.utc)
    assert utc_seconds(value) == "2026-11-09T23:59:59Z"


def test_naive_datetime_is_taken_as_utc():
    assert utc_seconds(dt.datetime(2026, 11, 9, 12, 0, 0)) == "2026-11-09T12:00:00Z"


@pytest.mark.parametrize(
    "text",
    [
        "2026-11-09T12:00:05Z",
        "2026-11-09T12:00:05.1234567Z",
        "2026-11-09T12:00:05.5Z",
        "2026-11-09T13:00:05+01:00",
        "2026-11-09T12:00:05",
    ],
)
def test_iso_strings_are_accepted(text):
    assert utc_seconds(text) == "2026-11-09T12:00:05Z"


def test_none_datetime_stays_none_and_other_types_are_refused():
    assert utc_seconds(None) is None
    with pytest.raises(TypeError):
        utc_seconds(12)


# --- Mailbox vs str ----------------------------------------------------------------------------


@pytest.mark.parametrize(
    "value",
    [
        ELMailbox("Boss@Example.COM", name="Boss"),
        Mailbox(name="Boss", email_address="boss@example.com"),
        "  BOSS@example.com ",
    ],
)
def test_mailboxes_of_both_libraries_and_str_give_one_address(value):
    assert address(value) == "boss@example.com"


@pytest.mark.parametrize("value", [None, "", "   ", ELMailbox(None, name="No address"), Mailbox(name="x")])
def test_no_address_is_none(value):
    assert address(value) is None


def test_address_fields_lowercase_plain_strings_but_subject_does_not():
    message = FakeMessage(sender="Boss@Example.com", subject="Hello World")
    assert normalise_field(message, "sender") == "boss@example.com"
    assert normalise_field(message, "subject") == "Hello World"


def test_recipient_lists_normalise_each_mailbox():
    message = FakeMessage(to_recipients=[ELMailbox("A@x.com"), Mailbox(email_address="b@x.com"), "C@x.com"])
    assert normalise_field(message, "to_recipients") == ["a@x.com", "b@x.com", "c@x.com"]


# --- None vs missing ---------------------------------------------------------------------------


def test_missing_attribute_and_missing_key_read_as_none():
    assert read_field(FakeMessage(), "is_read") is None
    assert read_field({"subject": "x"}, "is_read") is None
    assert read_field({"is_read": None}, "is_read") is None


def test_false_zero_and_empty_string_are_not_none():
    message = FakeMessage(is_read=False, has_attachments=0, subject="")
    assert normalise_field(message, "is_read") is False
    assert normalise_field(message, "has_attachments") == 0
    assert normalise_field(message, "subject") == ""


def test_ewsgraph_unsupported_field_is_marked_not_none():
    class Item:
        @property
        def size(self):
            raise UnsupportedField("Message", "size", reason="no Graph property")

    assert read_field(Item(), "size") == UNSUPPORTED
    assert normalise_field(Item(), "size") == UNSUPPORTED


def test_body_subclasses_become_plain_str():
    for value in (Body("text"), HTMLBody("<b>x</b>")):
        result = plain(value)
        assert type(result) is str and result == str(value)


def test_plain_keeps_bool_int_and_dates():
    assert plain(True) is True
    assert plain(3) == 3
    assert plain(dt.date(2026, 11, 9)) == "2026-11-09"
    assert plain(EWSDateTime(2026, 11, 9, 12, 0, 0, 5, tzinfo=UTC)) == "2026-11-09T12:00:00Z"


# --- items -------------------------------------------------------------------------------------


def _msg(mid, **fields):
    return FakeMessage(message_id=mid, subject=fields.pop("subject", "s"), **fields)


def test_items_are_keyed_by_message_id_in_order():
    result = normalise_items([_msg("<b@x>", is_read=True), _msg(" <a@x> ", is_read=False)], ["is_read"])
    assert result.order == ["<b@x>", "<a@x>"]
    assert result.records["<a@x>"] == {"is_read": False}
    assert not result.notes and not result.errors


def test_repeated_message_id_gets_a_suffix_and_one_note():
    result = normalise_items([_msg("<a@x>"), _msg("<a@x>"), _msg("<a@x>")], ["subject"])
    assert result.order == ["<a@x>", "<a@x> #2", "<a@x> #3"]
    assert len(result.notes) == 1 and "more than once" in result.notes[0]


def test_item_without_message_id_is_keyed_by_subject_and_sent_time():
    sent = dt.datetime(2026, 11, 9, 10, 0, 0, tzinfo=dt.timezone.utc)
    result = normalise_items([_msg(None, subject="Draft", datetime_sent=sent)], ["subject"])
    (key,) = result.order
    assert "Draft" in key and "2026-11-09T10:00:00Z" in key
    assert result.notes


def test_exceptions_in_results_are_errors_not_items():
    result = normalise_items(
        [_msg("<a@x>"), ValueError("ErrorItemNotFound https://h/p?token=s3cret")], ["subject"]
    )
    assert list(result.records) == ["<a@x>"]
    assert result.errors == ["ValueError: ErrorItemNotFound https://h/p?<redacted>"]


def test_values_rows_as_dicts_work_too():
    result = normalise_items([{"message_id": "<a@x>", "subject": "s"}], ["subject", "is_read"])
    assert result.records == {"<a@x>": {"subject": "s", "is_read": None}}


# --- folders -----------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("folder_class", "mail"),
    [
        ("IPF.Note", True),
        ("IPF.Note.OutlookHomepage", True),
        ("IPF.Appointment", False),
        ("IPF.Contact", False),
        ("IPF.Notes", False),
        (None, True),
        (UNSUPPORTED, True),
    ],
)
def test_mail_folder_classes(folder_class, mail):
    assert is_mail_folder_class(folder_class) is mail


def test_folders_keyed_by_name_with_class_kept_aside():
    folders = [
        FakeMessage(
            name="Inbox", folder_class="IPF.Note", total_count=3, unread_count=1, child_folder_count=0
        ),
        FakeMessage(name="Calendar", folder_class="IPF.Appointment", total_count=1),
    ]
    result = normalise_folders(folders, ["total_count", "unread_count"])
    assert result.records == {
        "Inbox": {"total_count": 3, "unread_count": 1},
        "Calendar": {"total_count": 1, "unread_count": None},
    }
    assert result.classes == {"Inbox": "IPF.Note", "Calendar": "IPF.Appointment"}


# --- the real exchangelib objects (only where exchangelib is installed: .venv, not .venv310) ------


def test_real_exchangelib_values():
    exchangelib = pytest.importorskip("exchangelib")
    tz = exchangelib.EWSTimeZone("Europe/Berlin")
    value = exchangelib.EWSDateTime(2026, 11, 9, 13, 0, 5, 123456, tzinfo=tz)
    assert utc_seconds(value) == "2026-11-09T12:00:05Z"
    assert utc_seconds(value.astimezone(exchangelib.UTC)) == "2026-11-09T12:00:05Z"
    assert address(exchangelib.Mailbox(name="Boss", email_address="Boss@Example.com")) == "boss@example.com"
    assert plain(exchangelib.HTMLBody("<p>x</p>")) == "<p>x</p>"
