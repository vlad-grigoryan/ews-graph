"""account.oof_settings on Graph's mailboxSettings/automaticRepliesSetting. Offline (MockTransport).

The read answer below is the tenant's (14.11.2026); exchangelib read the same mailbox over EWS as
OofSettings(state='Disabled', external_audience='All', start=today 09:00 UTC, end=tomorrow 09:00 UTC,
internal_reply=None, external_reply=None).
"""

import datetime as dt
from zoneinfo import ZoneInfo

import pytest

from ewsgraph import Account, Configuration, EWSDateTime, OofSettings
from ewsgraph.errors import MissingPermission
from ewsgraph.fields import UTC
from ewsgraph.testing import MockTransport

MAILBOX = "me@example.com"
OFF = {
    "status": "disabled",
    "externalAudience": "all",
    "internalReplyMessage": "",
    "externalReplyMessage": "",
    "scheduledStartDateTime": {"dateTime": "2026-11-14T09:00:00.0000000", "timeZone": "UTC"},
    "scheduledEndDateTime": {"dateTime": "2026-11-15T09:00:00.0000000", "timeZone": "UTC"},
}
LATER = dt.datetime.now(dt.timezone.utc).year + 2


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return Account(MAILBOX, config=Configuration(transport=transport))


def test_reading_as_exchangelib_reads_it(account, transport):
    transport.add(OFF)
    oof = account.oof_settings
    request = transport.requests[0]
    assert (request.method, request.path) == (
        "GET",
        f"/users/{MAILBOX}/mailboxSettings/automaticRepliesSetting",
    )
    assert (oof.state, oof.external_audience) == ("Disabled", "All")
    assert oof.start == EWSDateTime(2026, 11, 14, 9, tzinfo=UTC) and type(oof.start) is EWSDateTime
    assert oof.end == EWSDateTime(2026, 11, 15, 9, tzinfo=UTC)
    assert oof.internal_reply is None and oof.external_reply is None  # Graph's "" is exchangelib's None
    transport.add(OFF)
    account.oof_settings  # noqa: B018 - read again on every access, as in exchangelib
    assert len(transport.requests) == 2


def test_states_audiences_and_a_window_in_another_zone(account, transport):
    transport.add(
        {
            **OFF,
            "status": "scheduled",
            "externalAudience": "contactsOnly",
            "internalReplyMessage": "<p>Away</p>",
            "externalReplyMessage": "Away",
            "scheduledStartDateTime": {
                "dateTime": "2026-12-01T08:00:00",
                "timeZone": "W. Europe Standard Time",
            },
        }
    )
    oof = account.oof_settings
    assert (oof.state, oof.external_audience, oof.internal_reply) == ("Scheduled", "Known", "<p>Away</p>")
    assert oof.start == EWSDateTime(2026, 12, 1, 7, tzinfo=UTC)
    transport.add({**OFF, "status": "alwaysEnabled", "externalAudience": "none"})
    enabled = account.oof_settings
    assert (enabled.state, enabled.external_audience) == ("Enabled", "None")


def test_saving_scheduled_replies(account, transport):
    berlin = ZoneInfo("Europe/Berlin")
    oof = OofSettings(
        state=OofSettings.SCHEDULED,
        start=dt.datetime(LATER, 1, 5, 9, tzinfo=berlin),
        end=dt.datetime(LATER, 1, 9, 18, tzinfo=berlin),
        internal_reply="Back on Monday",
        external_reply="Out of office",
        external_audience="Known",
    )
    transport.add({})
    account.oof_settings = oof
    request = transport.requests[0]
    assert (request.method, request.path) == ("PATCH", f"/users/{MAILBOX}/mailboxSettings")
    assert request.json == {
        "automaticRepliesSetting": {
            "status": "scheduled",
            "externalAudience": "contactsOnly",
            "internalReplyMessage": "Back on Monday",
            "externalReplyMessage": "Out of office",
            "scheduledStartDateTime": {"dateTime": f"{LATER}-01-05T08:00:00", "timeZone": "UTC"},
            "scheduledEndDateTime": {"dateTime": f"{LATER}-01-09T17:00:00", "timeZone": "UTC"},
        }
    }
    assert oof.start.utcoffset() == dt.timedelta(0)  # exchangelib's clean() moves the window to UTC


def test_disabling_sends_empty_replies_as_exchangelib_does(account, transport):
    transport.add({})
    account.oof_settings = OofSettings(state=OofSettings.DISABLED)
    assert transport.requests[0].json == {
        "automaticRepliesSetting": {
            "status": "disabled",
            "externalAudience": "all",
            "internalReplyMessage": "",
            "externalReplyMessage": "",
        }
    }


@pytest.mark.parametrize(
    "oof",
    [
        OofSettings(state="Sometimes"),
        OofSettings(state=OofSettings.ENABLED, internal_reply="x"),  # both replies needed
        OofSettings(state=OofSettings.SCHEDULED, internal_reply="x", external_reply="y"),  # no window
        OofSettings(
            state=OofSettings.SCHEDULED,
            internal_reply="x",
            external_reply="y",
            start=EWSDateTime(LATER, 1, 2, tzinfo=UTC),
            end=EWSDateTime(LATER, 1, 1, tzinfo=UTC),
        ),
        OofSettings(
            state=OofSettings.SCHEDULED,
            internal_reply="x",
            external_reply="y",
            start=EWSDateTime(2020, 1, 1, tzinfo=UTC),
            end=EWSDateTime(2020, 1, 2, tzinfo=UTC),
        ),
        OofSettings(state=OofSettings.DISABLED, external_audience="Everyone"),
    ],
)
def test_exchangelibs_checks_come_before_any_request(account, transport, oof):
    with pytest.raises(ValueError):
        account.oof_settings = oof
    assert transport.requests == []


def test_only_oof_settings_can_be_assigned(account):
    with pytest.raises(ValueError, match="OofSettings"):
        account.oof_settings = None


def test_comparison_follows_exchangelib():
    off = OofSettings(state=OofSettings.DISABLED, internal_reply="old text")
    assert off == OofSettings(state=OofSettings.DISABLED)  # the server ignores the rest
    on = OofSettings(
        state=OofSettings.ENABLED,
        external_audience="All",
        internal_reply="a",
        external_reply="b",
        start=EWSDateTime(2026, 1, 1, tzinfo=UTC),
    )
    assert on == OofSettings(
        state=OofSettings.ENABLED, external_audience="All", internal_reply="a", external_reply="b"
    )  # the window of enabled replies is ignored
    assert on != off and hash(off) == hash(OofSettings(state=OofSettings.DISABLED))
    assert repr(off).startswith("OofSettings(state='Disabled', external_audience=None, start=None")


def test_permissions_are_named(account, transport):
    denied = {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
    transport.add(denied, status=403)
    with pytest.raises(MissingPermission) as info:
        account.oof_settings  # noqa: B018
    assert info.value.required == ("MailboxSettings.Read",)
    transport.add(denied, status=403)
    with pytest.raises(MissingPermission) as info:
        account.oof_settings = OofSettings(state=OofSettings.DISABLED)
    assert info.value.required == ("MailboxSettings.ReadWrite",)
