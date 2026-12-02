"""CalendarItem.uid (from Graph's iCalUId) and .sensitivity. Offline; uid checked against EWS on the
test tenant for 72 events and occurrences, 14.11.2026."""

import binascii

import pytest

from ewsgraph import EWSDateTime
from ewsgraph.errors import UnsupportedFeature
from ewsgraph.fields import UTC
from ewsgraph.items import CalendarItem
from ewsgraph.properties import UID, uid_from_ical_uid
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import make_account

OUTLOOK = (
    "040000008200E00074C5B7101A82E008000000002BA122AE0874DD01"
    "000000000000000010000000BFE8B1B70E176949B3BF88C4704F66FE"
)
START = EWSDateTime(2026, 12, 1, 10, tzinfo=UTC)


def test_uid_as_ews_gives_it():
    assert uid_from_ical_uid(OUTLOOK) == OUTLOOK  # an Outlook event: the id itself
    occurrence = OUTLOOK[:32] + "07EA0B0E" + OUTLOOK[40:]  # the occurrence of 14.11.2026 in its bytes 16-19
    assert uid_from_ical_uid(occurrence) == OUTLOOK  # EWS: the series' id for every occurrence
    own = binascii.hexlify(UID("97fead7a-d4aa-4e1b")).decode().upper()  # created with a UID of its own
    assert uid_from_ical_uid(own) == "97fead7a-d4aa-4e1b"
    assert uid_from_ical_uid(None) is None and uid_from_ical_uid("not hex") == "not hex"


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_both_are_read_with_the_event(account, transport):
    transport.add({"value": [{"id": "E1", "subject": "x", "iCalUId": OUTLOOK, "sensitivity": "private"}]})
    (event,) = account.calendar.all()
    assert (event.uid, event.sensitivity) == (OUTLOOK, "Private")
    select = transport.requests[0].params["$select"].split(",")
    assert "iCalUId" in select and "sensitivity" in select


def test_sensitivity_is_written_and_filtered(account, transport):
    transport.add({"id": "E1", "changeKey": "ck", "sensitivity": "confidential"})
    event = CalendarItem(
        account=account,
        folder=account.calendar,
        subject="x",
        start=START,
        end=START.replace(hour=11),
        sensitivity="Confidential",
    )
    event.save()
    assert transport.requests[0].json["sensitivity"] == "confidential"
    transport.add({"value": []})
    list(account.calendar.filter(sensitivity="Private"))
    assert transport.requests[1].params["$filter"] == "sensitivity eq 'private'"
    with pytest.raises(ValueError):
        CalendarItem(
            account=account, folder=account.calendar, start=START, end=START, sensitivity="Secret"
        ).save()


def test_a_new_event_cannot_get_a_uid_of_its_own(account, transport):
    event = CalendarItem(
        account=account,
        folder=account.calendar,
        subject="x",
        start=START,
        end=START.replace(hour=11),
        uid="my-uid",
    )
    with pytest.raises(UnsupportedFeature, match="iCalUId"):
        event.save()
    (result,) = account.bulk_create(
        account.calendar, [CalendarItem(subject="y", start=START, end=START, uid="u")]
    )
    assert isinstance(result, UnsupportedFeature)
    assert transport.requests == []  # refused before any request
