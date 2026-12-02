"""item.headers and item.received_by on Graph (internetMessageHeaders; PR_RECEIVED_BY_* MAPI
properties). Offline (MockTransport); checked against EWS on the test tenant, 14.11.2026."""

from urllib.parse import unquote

import pytest

from ewsgraph.errors import UnsupportedField
from ewsgraph.fields import Mailbox
from ewsgraph.items import Message
from ewsgraph.properties import MessageHeader
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

HEADERS = [
    {"name": "Received", "value": "from a by b"},
    {"name": "From", "value": "Someone <someone@example.com>"},
    {"name": "To", "value": "me@example.com"},
    {"name": "CC", "value": "other@example.com"},
    {"name": "Message-ID", "value": "<m1@example.com>"},
]
EXPECTED = [
    MessageHeader(name="Received", value="from a by b"),
    MessageHeader(name="Message-ID", value="<m1@example.com>"),
]
RECEIVED = [{"id": "String 0x5d07", "value": "me@example.com"}, {"id": "String 0x40", "value": "Me"}]


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def message(account):
    return Message(account=account, folder=account.inbox, id="M1", changekey="ck")


def test_headers_without_the_address_headers_ews_leaves_out(account, transport):
    transport.add({"internetMessageHeaders": HEADERS})
    msg = message(account)
    assert msg.headers == EXPECTED and msg.headers == EXPECTED  # read once
    (request,) = transport.requests
    assert (request.path, request.params) == (
        f"/users/{MAILBOX}/messages/M1",
        {"$select": "internetMessageHeaders"},
    )
    transport.add({})  # a draft has none
    msg.changekey = "ck2"
    assert msg.headers is None


def test_only_headers_brings_them_with_the_query(account, transport):
    transport.add({"value": [{"id": "M1", "changeKey": "ck", "internetMessageHeaders": HEADERS}]})
    (msg,) = account.inbox.all().only("subject", "headers")
    assert transport.requests[0].params["$select"] == "subject,internetMessageHeaders,changeKey"
    assert msg.headers == EXPECTED and len(transport.requests) == 1


def test_received_by_from_the_mapi_properties(account, transport):
    transport.add({"id": "M1", "singleValueExtendedProperties": RECEIVED})
    assert message(account).received_by == Mailbox(name="Me", email_address="me@example.com")
    (request,) = transport.requests
    assert request.params == {
        "$select": "id",
        "$expand": "singleValueExtendedProperties($filter=id eq 'String 0x5D07' or id eq 'String 0x0040')",
    }
    transport.add({"id": "M2"})  # a sent message or a draft: nobody received it
    assert Message(account=account, id="M2", changekey="ck").received_by is None


def test_a_query_reads_received_by_in_batches(account, transport):
    transport.add({"value": [{"id": f"M{n}", "changeKey": "ck"} for n in range(3)]})
    transport.add(
        {
            "responses": [
                {
                    "id": str(n),
                    "status": 200,
                    "headers": {},
                    "body": {"id": f"M{n}", "singleValueExtendedProperties": RECEIVED},
                }
                for n in range(3)
            ]
        }
    )
    assert [m.received_by.email_address for m in account.inbox.all()] == ["me@example.com"] * 3
    batch = transport.requests[1]
    url = batch.json["requests"][0]["url"]
    assert batch.path == "/$batch" and len(batch.json["requests"]) == 3
    assert unquote(url) == (
        f"/users/{MAILBOX}/messages/M0?$select=id&$expand=singleValueExtendedProperties("
        "$filter=id eq 'String 0x5D07' or id eq 'String 0x0040')"
    )


def test_neither_can_be_filtered(account):
    for name in ("headers", "received_by"):
        with pytest.raises(UnsupportedField):
            list(account.inbox.filter(**{name: "x"}))
