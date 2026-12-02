"""Every public name of exchangelib 5.6 imports from ewsgraph. Offline.

A missing name fails a whole script at import, even when the code that uses it never runs (found
11.11.2026 with the exchangelib docs' OAuth example). So each name is either working, or raises an
explaining error before any request: when it comes, or why Microsoft Graph cannot do it.
"""

import warnings
from types import SimpleNamespace

import pytest

import ewsgraph
from ewsgraph import Account, Configuration, Message, OAuth2Credentials
from ewsgraph.errors import UnsupportedCredentials, UnsupportedFeature
from ewsgraph.testing import MockTransport

# exchangelib.__all__ of 5.6 (exchangelib itself is optional, so the list is written out)
EXCHANGELIB_NAMES = (
    "AcceptItem",
    "Account",
    "Attendee",
    "BASIC",
    "BaseProtocol",
    "Body",
    "Build",
    "CBA",
    "CalendarItem",
    "CancelCalendarItem",
    "Configuration",
    "Contact",
    "Credentials",
    "DEEP",
    "DELEGATE",
    "DIGEST",
    "DLMailbox",
    "DeclineItem",
    "DistributionList",
    "EWSDate",
    "EWSDateTime",
    "EWSTimeZone",
    "ExtendedProperty",
    "FailFast",
    "FaultTolerance",
    "FileAttachment",
    "Folder",
    "FolderCollection",
    "ForwardItem",
    "GSSAPI",
    "HTMLBody",
    "IMPERSONATION",
    "Identity",
    "ItemAttachment",
    "ItemId",
    "Mailbox",
    "Message",
    "NTLM",
    "NoVerifyHTTPAdapter",
    "O365InteractiveConfiguration",
    "OAUTH2",
    "OAuth2AuthorizationCodeCredentials",
    "OAuth2Credentials",
    "OAuth2LegacyCredentials",
    "OofSettings",
    "PostItem",
    "PostReplyItem",
    "Q",
    "ReplyAllToItem",
    "ReplyToItem",
    "Room",
    "RoomList",
    "RootOfHierarchy",
    "SHALLOW",
    "SSPI",
    "TLSClientAuth",
    "Task",
    "TentativelyAcceptItem",
    "UID",
    "UTC",
    "UTC_NOW",
    "Version",
    "__version__",
    "close_connections",
    "discover",
)

NOT_IN_GRAPH = ("DistributionList", "PostItem", "PostReplyItem")


def test_every_exchangelib_name_imports():
    assert len(EXCHANGELIB_NAMES) == 65
    missing = [name for name in EXCHANGELIB_NAMES if not hasattr(ewsgraph, name)]
    assert missing == []
    assert not [n for n in EXCHANGELIB_NAMES if n != "__version__" and n not in ewsgraph.__all__]


def test_the_list_matches_the_installed_exchangelib():
    exchangelib = pytest.importorskip("exchangelib")
    assert sorted(exchangelib.__all__) == sorted(EXCHANGELIB_NAMES)


# --- names that work ------------------------------------------------------------------------------


def test_version_and_build_are_accepted_and_ignored():
    from ewsgraph.version import EXCHANGE_2016, EXCHANGE_O365, Build, Version

    assert EXCHANGE_O365 == Build(15, 20) > EXCHANGE_2016 and str(EXCHANGE_2016) == "15.1.0.0"
    config = Configuration(credentials=object(), version=Version(build=EXCHANGE_O365))
    assert config.version.build is EXCHANGE_O365
    assert ewsgraph.Version is Version and ewsgraph.Build is Build


def test_item_id_and_uid():
    item_id = ewsgraph.ItemId("AAMk=", "CQAAA")
    assert (item_id.id, item_id.changekey) == ("AAMk=", "CQAAA")
    # exchangelib 5.6: UID('261cbc18-1f65-5a0a-bd11-23b1e224cc2f').hex()
    assert ewsgraph.UID("261cbc18-1f65-5a0a-bd11-23b1e224cc2f").hex() == (
        "040000008200e00074c5b7101a82e0080000000000000000000000000000000000000000310000007643616c2d"
        "5569640100000032363163626331382d316636352d356130612d626431312d32336231653232346363326600"
    )


def test_traversal_constants():
    assert (ewsgraph.SHALLOW, ewsgraph.DEEP) == ("Shallow", "Deep")


def test_close_connections_closes_what_ewsgraph_opened():
    credentials = OAuth2Credentials("id", "secret", "contoso.onmicrosoft.com")
    owned = Configuration(credentials=credentials)
    first = owned.transport
    explicit_transport = MockTransport()
    explicit = Configuration(credentials=credentials, transport=explicit_transport)
    explicit_transport.close = lambda: pytest.fail("a transport passed in belongs to the caller")
    ewsgraph.close_connections()
    assert first.http_client.is_closed
    assert explicit.transport is explicit_transport
    second = owned.transport  # used again: a new connection pool
    assert second is not first and not second.http_client.is_closed
    ewsgraph.close_connections()


def test_root_is_a_root_of_hierarchy():
    account = Account("me@example.com", config=Configuration(transport=MockTransport()))
    assert isinstance(account.root, ewsgraph.RootOfHierarchy)
    assert ewsgraph.RootOfHierarchy.get_distinguished(account) is account.root
    assert repr(account.root) == "WellKnownFolder('msgfolderroot')"


@pytest.fixture
def message():
    transport = MockTransport()
    account = SimpleNamespace(
        transport=transport, mailbox_path="/users/me@example.com", primary_smtp_address="me@example.com"
    )
    return Message(account=account, id="m1", changekey="ck", author="author@example.com"), transport


def test_create_reply_returns_the_exchangelib_classes(message):
    item, _ = message
    assert type(item.create_reply(None, "hi")) is ewsgraph.ReplyToItem
    assert type(item.create_reply_all(None, "hi")) is ewsgraph.ReplyAllToItem
    assert type(item.create_forward(None, "hi", ["to@x"])) is ewsgraph.ForwardItem


def test_a_reply_built_the_exchangelib_way_sends(message):
    item, transport = message
    transport.add(status=202)
    reply = ewsgraph.ReplyToItem(
        account=item.account,
        reference_item_id=ewsgraph.ItemId("m1", "ck"),
        new_body="Thanks",
        to_recipients=["author@example.com"],
    )
    reply.send()
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", "/users/me@example.com/messages/m1/reply")
    assert request.json["comment"] == "Thanks"
    with pytest.raises(UnsupportedFeature, match="is_read_receipt_requested"):
        ewsgraph.ForwardItem(
            account=item.account, reference_item_id=("m1", "ck"), is_read_receipt_requested=True
        )


# --- names that explain why they do not work ------------------------------------------------------


def test_former_placeholders_are_the_working_classes():
    assert ewsgraph.DLMailbox(email_address="list@example.com").email_address == "list@example.com"
    task = ewsgraph.Task(subject="Write the report")
    assert (task.subject, task.status, task.percent_complete) == ("Write the report", "NotStarted", 0)


def test_delegated_sign_in_names_are_the_working_classes():
    from ewsgraph.auth import delegated

    assert ewsgraph.OAuth2LegacyCredentials is delegated.OAuth2LegacyCredentials
    assert ewsgraph.OAuth2AuthorizationCodeCredentials is delegated.OAuth2AuthorizationCodeCredentials
    assert issubclass(ewsgraph.O365InteractiveConfiguration, ewsgraph.Configuration)
    assert ewsgraph.OAuth2LegacyCredentials.delegated and not ewsgraph.OAuth2Credentials.delegated


@pytest.mark.parametrize("name", NOT_IN_GRAPH)
def test_not_in_graph(name):
    with pytest.raises(UnsupportedFeature, match=rf"^{name} cannot work with Microsoft Graph: \S"):
        getattr(ewsgraph, name)()


def test_oof_settings_is_exchangelibs_class():
    from ewsgraph.settings import OofSettings

    assert ewsgraph.OofSettings is OofSettings
    assert OofSettings.STATE_CHOICES == ("Enabled", "Scheduled", "Disabled")


def test_extended_property_registers_as_in_exchangelib():
    class LunchMenu(ewsgraph.ExtendedProperty):
        property_set_id = "12345678-1234-1234-1234-123456781234"
        property_name = "Catering"
        property_type = "StringArray"

    Message.register("lunch_menu", LunchMenu)
    try:
        assert Message().lunch_menu is None and LunchMenu(value=["soup"]).value == ["soup"]
        with pytest.raises(ValueError, match="already registered"):
            Message.register("lunch_menu", LunchMenu)
    finally:
        Message.deregister("lunch_menu")
    with pytest.raises(ValueError, match="not registered"):
        Message.deregister("lunch_menu")


def test_account_features_explain_instead_of_attribute_error():
    transport = MockTransport()
    account = Account("me@example.com", config=Configuration(transport=transport))
    planned = r"^account\.protocol\.convert_ids\(\) is planned.*translateExchangeIds"
    with pytest.raises(UnsupportedFeature, match=planned):
        account.protocol.convert_ids([])
    assert transport.requests == []


def test_discover_is_not_needed():
    with pytest.raises(UnsupportedFeature, match=r"graph\.microsoft\.com.*Use instead: .*autodiscover=False"):
        ewsgraph.discover("me@example.com")


def test_on_premises_connection_settings():
    from ewsgraph.protocol import BaseProtocol, NoVerifyHTTPAdapter, TLSClientAuth

    with pytest.warns(UserWarning, match="ignored: Graph's certificate is always verified"):
        BaseProtocol.HTTP_ADAPTER_CLS = NoVerifyHTTPAdapter
    with pytest.warns(UserWarning, match="USERAGENT is ignored"):
        BaseProtocol.USERAGENT = "my-script/1.0"
    with pytest.raises(UnsupportedCredentials, match="Entra ID.*Use instead: .*certificate="):
        BaseProtocol.HTTP_ADAPTER_CLS = TLSClientAuth
    with pytest.raises(UnsupportedCredentials, match="^TLSClientAuth cannot work with Microsoft Graph"):
        TLSClientAuth()
    TLSClientAuth.cert_file = "/path/client.pem"  # exchangelib scripts set this; harmless
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        BaseProtocol.HTTP_ADAPTER_CLS = None
        BaseProtocol.USERAGENT = None


# --- exchangelib.recurrence and the calendar names ------------------------------------------------


def test_recurrence_module_matches_the_installed_exchangelib():
    """Same public names, and the same str() for the same values (scripts print these)."""
    el_recurrence = pytest.importorskip("exchangelib.recurrence")
    el_fields = pytest.importorskip("exchangelib.fields")
    from ewsgraph import fields, recurrence

    el_classes = {
        n
        for n, v in vars(el_recurrence).items()
        if isinstance(v, type) and v.__module__ == el_recurrence.__name__
    }
    assert sorted(n for n in el_classes if not hasattr(recurrence, n)) == []
    for name in (
        "MONDAY",
        "SUNDAY",
        "DAY",
        "WEEK_DAY",
        "WEEKEND_DAY",
        "FIRST",
        "LAST",
        "JANUARY",
        "DECEMBER",
        "WEEKDAY_NAMES",
        "WEEKDAYS",
        "MONTHS",
        "WEEK_NUMBERS",
    ):
        assert getattr(fields, name) == getattr(el_fields, name)
    import exchangelib

    def both(cls_name, **kwargs):
        return getattr(el_recurrence, cls_name)(**kwargs), getattr(recurrence, cls_name)(**kwargs)

    cases = [
        ("WeeklyPattern", dict(interval=3, weekdays=[1, 3])),
        ("RelativeMonthlyPattern", dict(interval=1, weekday=9, week_number=5)),
        ("RelativeYearlyPattern", dict(weekday=8, week_number=1, month=3)),
        ("AbsoluteMonthlyPattern", dict(interval=2, day_of_month=31)),
        ("AbsoluteYearlyPattern", dict(day_of_month=24, month=12)),
        ("DailyPattern", dict(interval=2)),
        ("NumberedPattern", dict(start=exchangelib.EWSDate(2026, 11, 23), number=6)),
        (
            "EndDatePattern",
            dict(start=exchangelib.EWSDate(2026, 12, 8), end=exchangelib.EWSDate(2027, 3, 31)),
        ),
        ("NoEndPattern", dict(start=exchangelib.EWSDate(2026, 12, 1))),
    ]
    for cls_name, kwargs in cases:
        theirs, ours = both(cls_name, **kwargs)
        assert (str(ours), repr(ours)) == (str(theirs), repr(theirs)), cls_name


def test_calendar_item_names_match_exchangelib_items():
    el_items = pytest.importorskip("exchangelib.items")
    from exchangelib.items import calendar_item as el_calendar_item

    from ewsgraph import items

    for name in (
        "MeetingRequest",
        "MeetingResponse",
        "MeetingCancellation",
        "MeetingMessage",
        "AcceptItem",
        "TentativelyAcceptItem",
        "DeclineItem",
        "CancelCalendarItem",
    ):
        assert hasattr(items, name), name
        assert not issubclass(getattr(items, name), items.Message)
        assert not issubclass(getattr(el_items, name), el_items.Message)
    for name in ("SINGLE", "OCCURRENCE", "EXCEPTION", "RECURRING_MASTER", "CALENDAR_ITEM_CHOICES"):
        assert getattr(items, name) == getattr(el_calendar_item, name)
