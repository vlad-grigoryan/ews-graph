"""account.protocol.close() (exchangelib's Protocol.close()). Offline."""

from ewsgraph import Account, Configuration, OAuth2Credentials
from ewsgraph.testing import MockTransport


def test_close_closes_the_own_connections_and_the_account_stays_usable(monkeypatch):
    config = Configuration(credentials=OAuth2Credentials("client", "secret", "contoso.onmicrosoft.com"))
    account = Account("me@example.com", config=config)
    first = account.transport
    closed = []
    monkeypatch.setattr(first, "close", lambda: closed.append(True))
    account.protocol.close()
    assert closed == [True]
    assert account.transport is not first  # the next request opens a new connection pool


def test_a_transport_passed_in_is_the_callers():
    transport = MockTransport()
    account = Account("me@example.com", config=Configuration(transport=transport))
    account.protocol.close()
    assert account.transport is transport
