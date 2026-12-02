"""Signed in as the test mailbox's user (delegated permissions, ewsgraph-test-delegated).

Needs EWSGRAPH_DELEGATED_CLIENT_ID/_SECRET (tools/tenant/setup.ps1) and a saved refresh token
(tools/tenant/delegated_login.py, once); otherwise every test here is skipped.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import stat
import uuid

import pytest
from helpers import poll, run_prefix

from ewsgraph import (
    DELEGATE,
    UTC,
    Account,
    CalendarItem,
    EWSDateTime,
    Message,
    OAuth2AuthorizationCodeCredentials,
    OAuth2LegacyCredentials,
)
from ewsgraph.auth import AuthenticationError, decode_payload
from ewsgraph.auth.delegated import GRAPH_AUDIENCES
from ewsgraph.testing.live import DELEGATED_TOKEN_FILE, live_delegated_credentials

pytestmark = pytest.mark.live

EWS_SCOPE = "https://outlook.office365.com/.default"


@pytest.fixture(scope="module")
def user(live_config):
    try:
        credentials = live_delegated_credentials(live_config)
    except LookupError as exc:
        pytest.skip(str(exc))
    account = Account(live_config.mailbox, credentials=credentials, access_type=DELEGATE)
    yield account, credentials
    account.config.transport.close()


def test_the_token_is_the_users_with_delegated_permissions(user, live_config):
    _, credentials = user
    claims = decode_payload(credentials.get_token())
    assert claims["aud"] in GRAPH_AUDIENCES
    assert "roles" not in claims  # no application permission at all
    assert {"Mail.ReadWrite", "Mail.Send", "Calendars.ReadWrite"} <= set(claims["scp"].split())
    assert claims["upn"].lower() == live_config.mailbox.lower()
    assert credentials.access_token["refresh_token"]
    saved = json.loads(DELEGATED_TOKEN_FILE.read_text(encoding="utf-8"))
    assert saved["refresh_token"] == credentials.access_token["refresh_token"]  # saved back
    assert stat.S_IMODE(os.stat(DELEGATED_TOKEN_FILE).st_mode) == 0o600


def test_mail_as_the_user(user):
    account, _ = user
    subject = run_prefix() + "-delegated-mail"
    Message(account=account, subject=subject, body="ewsgraph delegated live test",
            to_recipients=[account.primary_smtp_address]).send_and_save()
    try:
        item = poll(lambda: list(account.inbox.filter(subject=subject)))[0]
        assert item.sender.email_address.lower() == account.primary_smtp_address.lower()
        item.is_read = True
        item.save(update_fields=["is_read"])
        assert poll(lambda: [m for m in account.inbox.filter(subject=subject) if m.is_read])
        assert poll(lambda: list(account.sent.filter(subject=subject)))
    finally:
        for folder in (account.inbox, account.sent):
            for message in list(folder.filter(subject=subject)):
                message.delete()


def test_calendar_as_the_user(user):
    account, _ = user
    subject = run_prefix() + "-delegated-event"
    start = EWSDateTime.now(UTC).replace(microsecond=0) + dt.timedelta(days=3)
    item = CalendarItem(account=account, folder=account.calendar, subject=subject, start=start,
                        end=start + dt.timedelta(minutes=30), body="ewsgraph delegated live test")
    item.save()
    try:
        found = list(account.calendar.view(start - dt.timedelta(hours=1), start + dt.timedelta(hours=1)))
        assert subject in [event.subject for event in found]
    finally:
        item.delete()


def test_a_refused_token_is_replaced(user):
    account, credentials = user
    old = credentials.get_token()
    new = credentials.get_token(force_refresh=True, rejected_token=old)
    assert new != old
    assert credentials.get_token(force_refresh=True, rejected_token=old) == new  # no second fetch
    assert account.inbox.all().count() >= 0


def test_an_exchangelib_ews_token_is_swapped_for_a_graph_token(user, live_config):
    """What an exchangelib app has saved: an EWS access token and its refresh token."""
    if not live_config.ews_enabled:
        pytest.skip("EWS is off for this tenant (setup.ps1 -SkipEws): the app has no EWS.AccessAsUser.All")
    import msal

    _, credentials = user
    app = msal.ConfidentialClientApplication(
        live_config.delegated_client_id, client_credential=live_config.delegated_client_secret,
        authority=f"https://login.microsoftonline.com/{live_config.tenant_id}",
    )
    ews = app.acquire_token_by_refresh_token(credentials.access_token["refresh_token"], scopes=[EWS_SCOPE])
    assert "access_token" in ews, ews.get("error")
    assert decode_payload(ews["access_token"])["aud"] == "https://outlook.office365.com"
    saved_by_exchangelib = OAuth2AuthorizationCodeCredentials(
        client_id=live_config.delegated_client_id, client_secret=live_config.delegated_client_secret,
        tenant_id=live_config.tenant_id,
        access_token={"access_token": ews["access_token"], "refresh_token": ews["refresh_token"],
                      "expires_in": ews["expires_in"], "token_type": "Bearer"},
    )
    account = Account(live_config.mailbox, credentials=saved_by_exchangelib, access_type=DELEGATE)
    try:
        assert account.inbox.all().count() >= 0
        assert decode_payload(saved_by_exchangelib.get_token())["aud"] in GRAPH_AUDIENCES
    finally:
        account.config.transport.close()


def test_password_flow_request_reaches_entra(live_config):
    """ROPC for a user that does not exist (never a real password): Entra ID looks the user up, so the
    request itself (client, secret, scope) was accepted."""
    if not (live_config.delegated_client_id and live_config.delegated_client_secret):
        pytest.skip("EWSGRAPH_DELEGATED_CLIENT_ID/_SECRET are not set")
    domain = live_config.mailbox.split("@", 1)[1]
    nobody = OAuth2LegacyCredentials(
        f"ewsgraph-nobody-{uuid.uuid4().hex[:8]}@{domain}", "not-a-password-" + uuid.uuid4().hex,
        client_id=live_config.delegated_client_id, client_secret=live_config.delegated_client_secret,
        tenant_id=live_config.tenant_id,
    )
    with pytest.raises(AuthenticationError) as info:
        nobody.get_token()
    assert info.value.aadsts in (50034, 50126), str(info.value)
    assert "user 'ewsgraph-nobody-" in str(info.value)
