"""exchangelib's lookups on the real Message model: contains / i* / not / exists / exclude / ~Q.

What Graph filters goes into $filter; what Graph cannot decide (case-sensitive text matches, substrings
of categories) is checked after Graph's answer. Behaviour checked against EWS on the test tenant
12.11.2026 (tools: scratchpad probe_filters*.py, live: tests/live/test_tenant.py).
"""

from __future__ import annotations

import pytest

from ewsgraph import Q, errors
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

INBOX = f"/users/{MAILBOX}/mailFolders/inbox/messages"
FLOOR = "receivedDateTime ge 1601-01-01T00:00:00Z"


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def msg(n, subject=None, **extra):
    return {"id": f"m{n}", "subject": subject, **extra}


def subjects(qs):
    return [m.subject for m in qs]


def sent_filter(transport, n=0):
    return transport.requests[n].params.get("$filter")


# --- what goes to Graph --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "kwargs,expected",
    [
        ({"subject": "A"}, "subject eq 'A'"),
        ({"subject__iexact": "A"}, "subject eq 'A'"),
        ({"subject__exact": "A"}, "subject eq 'A'"),  # + the case check here
        ({"subject__contains": "A"}, "contains(subject,'A')"),  # + the case check here
        ({"subject__icontains": "it's"}, "contains(subject,'it''s')"),
        ({"subject__startswith": "A"}, "startswith(subject,'A')"),  # + the case check here
        ({"subject__istartswith": "A"}, "startswith(subject,'A')"),
        ({"subject__not": "A"}, "subject ne 'A'"),
        ({"subject__exists": True}, "subject ne null"),
        ({"subject__exists": False}, "not(subject ne null)"),
        ({"subject__in": ["A", "B"]}, "(subject eq 'A' or subject eq 'B')"),
        ({"sender__contains": "boss"}, "contains(sender/emailAddress/address,'boss')"),
        ({"sender__exact": "Boss@x.com"}, "sender/emailAddress/address eq 'Boss@x.com'"),
        ({"author__istartswith": "boss@"}, "startswith(from/emailAddress/address,'boss@')"),
        ({"categories": "Blue"}, "categories/any(c:c eq 'Blue')"),
        ({"categories__contains": ["Blue", "Red"]},
         "categories/any(c:c eq 'Blue') and categories/any(c:c eq 'Red')"),
        ({"categories__in": ["Blue", "Red"]},
         "(categories/any(c:c eq 'Blue') or categories/any(c:c eq 'Red'))"),
        ({"categories__not": "Blue"}, "not(categories/any(c:c eq 'Blue'))"),
        ({"categories__exists": True}, "categories/any()"),
        ({"body__icontains": "hello"}, "contains(body/content,'hello')"),
        ({"body__contains": "Hello"}, "contains(body/content,'Hello')"),
        ({"message_id": "<a@b>"}, "internetMessageId eq '<a@b>'"),
        ({"importance__exact": "High"}, "importance eq 'high'"),
        ({"is_read__not": True}, "isRead ne true"),
        ({"has_attachments__exists": False}, "not(hasAttachments ne null)"),
    ],
)
def test_graph_filter(account, transport, kwargs, expected):
    transport.add({"value": []})
    list(account.inbox.filter(**kwargs))
    assert sent_filter(transport) == expected


def test_exclude_and_negated_q(account, transport):
    for _ in range(3):
        transport.add({"value": []})
    list(account.inbox.exclude(subject="A", is_read=True))
    list(account.inbox.filter(~Q(subject="A") | Q(importance="High")))
    list(account.inbox.filter(~~Q(subject="A")))  # double negation is the condition itself
    assert [sent_filter(transport, n) for n in range(3)] == [
        "not((subject eq 'A' and isRead eq true))",
        "(not(subject eq 'A') or importance eq 'high')",
        "subject eq 'A'",
    ]


def test_exclude_keeps_graphs_order_by_rule(account, transport):
    transport.add({"value": []})
    list(account.inbox.exclude(is_read=True).order_by("-datetime_received"))
    params = transport.requests[0].params
    assert params["$filter"] == f"{FLOOR} and not(isRead eq true)"
    assert params["$orderby"] == "receivedDateTime desc"


def test_empty_q_and_empty_contains_list_match_everything(account, transport):
    transport.add({"value": []})
    transport.add({"value": []})
    list(account.inbox.filter(~Q()))
    list(account.inbox.filter(categories__contains=[]))
    assert all("$filter" not in r.params for r in transport.requests)


def test_in_an_empty_list_sends_nothing(account, transport):
    qs = account.inbox.filter(subject__in=[])
    assert list(qs) == [] and qs.count() == 0 and qs.exists() is False
    assert transport.requests == []
    transport.add({"value": []})
    list(account.inbox.exclude(subject__in=[]))  # not in nothing: everything
    assert "$filter" not in transport.requests[0].params


@pytest.mark.parametrize(
    "kwargs,error",
    [
        ({"is_read__contains": "x"}, errors.InvalidQuery),  # EWS: Contains works on strings only
        ({"datetime_received__startswith": "2026"}, errors.InvalidQuery),
        ({"subject__contains": 5}, errors.InvalidQuery),
        ({"subject__exists": "yes"}, errors.InvalidQuery),
        ({"subject__in": "AB"}, errors.InvalidQuery),
        ({"subject__range": ("A",)}, errors.InvalidQuery),
        ({"categories__gt": "A"}, errors.InvalidQuery),
        ({"body__startswith": "Hi"}, errors.UnsupportedQuery),
        ({"subject__endswith": "A"}, errors.InvalidQuery),
    ],
)
def test_refused_before_any_request(account, transport, kwargs, error):
    with pytest.raises(error):
        list(account.inbox.filter(**kwargs))
    assert transport.requests == []


# --- what is checked here ------------------------------------------------------------------------


def test_contains_matches_case_as_exchangelib(account, transport):
    transport.add({"value": [msg(1, "Box delivery"), msg(2, "BOX"), msg(3, "Inbox"), msg(4, None)]})
    assert subjects(account.inbox.filter(subject__contains="Box")) == ["Box delivery"]


@pytest.mark.parametrize(
    "kwargs,expected",
    [
        ({"subject__startswith": "Re"}, ["Re: plan"]),
        ({"subject__exact": "Re: plan"}, ["Re: plan"]),
        ({"subject__icontains": "re"}, ["Re: plan", "RE: PLAN", "re: plan"]),  # Graph decides: no check
    ],
)
def test_case_checks(account, transport, kwargs, expected):
    transport.add({"value": [msg(1, "Re: plan"), msg(2, "RE: PLAN"), msg(3, "re: plan")]})
    assert subjects(account.inbox.filter(**kwargs)) == expected


def test_case_check_under_exclude_is_not_sent_to_graph(account, transport):
    """not(contains(...)) in Graph would drop "BOX" too, which exchangelib keeps."""
    transport.add({"value": [msg(1, "Box"), msg(2, "BOX"), msg(3, "Other"), msg(4, None)]})
    assert subjects(account.inbox.exclude(subject__contains="Box")) == ["BOX", "Other", None]
    assert "$filter" not in transport.requests[0].params


def test_only_the_conjuncts_graph_cannot_decide_are_checked(account, transport):
    transport.add({"value": [msg(1, "Box", isRead=False), msg(2, "BOX", isRead=False)]})
    qs = account.inbox.filter(is_read=False).exclude(subject__contains="Box")
    assert subjects(qs) == ["BOX"]
    assert sent_filter(transport) == "isRead eq false"


def test_a_check_inside_or_tests_the_whole_or(account, transport):
    transport.add({"value": [
        msg(1, "box", sender={"emailAddress": {"address": "BOSS@x.com"}}),  # sender matches
        msg(2, "box", sender={"emailAddress": {"address": "other@x.com"}}),  # neither
        msg(3, "Box", sender={"emailAddress": {"address": "other@x.com"}}),  # subject matches
    ]})
    qs = account.inbox.filter(Q(sender="boss@x.com") | Q(subject__contains="Box"))
    assert [m.id for m in qs] == ["m1", "m3"]
    assert sent_filter(transport) == (
        "(sender/emailAddress/address eq 'boss@x.com' or contains(subject,'Box'))"
    )


def test_categories_substring_is_checked_here(account, transport):
    transport.add({"value": [
        msg(1, "a", categories=["Blue category"]),
        msg(2, "b", categories=["BLUE"]),
        msg(3, "c", categories=[]),
    ]})
    assert subjects(account.inbox.filter(categories__contains="Blue")) == ["a"]
    assert "$filter" not in transport.requests[0].params
    transport.add({"value": [msg(1, "a", categories=["Blue category"]), msg(2, "b", categories=["BLUE"])]})
    assert subjects(account.inbox.filter(categories__icontains="blue")) == ["a", "b"]


def test_body_contains_is_graphs_answer(account, transport):
    """EWS and Graph both search the body through the content index, ignoring case: no check here."""
    transport.add({"value": [
        msg(1, "a", body={"contentType": "text", "content": "Hello there"}),
        msg(2, "b", body={"contentType": "html", "content": "<p>HELLO</p>"}),
    ]})
    assert subjects(account.inbox.filter(body__contains="Hello")) == ["a", "b"]


def test_slices_count_and_exists_with_a_check(account, transport):
    page1 = [msg(1, "Box 1"), msg(2, "BOX"), msg(3, "Box 2")]
    page2 = [msg(4, "box"), msg(5, "Box 3"), msg(6, "Box 4")]
    transport.add({"value": page1, "@odata.nextLink": "https://graph.microsoft.com/v1.0/next"})
    transport.add({"value": page2})
    qs = account.inbox.filter(subject__contains="Box")
    assert subjects(qs[1:3]) == ["Box 2", "Box 3"]  # cut after the check, across pages
    first = transport.requests[0].params
    assert "$skip" not in first and first["$top"] == "100"

    transport.add({"value": page1, "@odata.nextLink": "https://graph.microsoft.com/v1.0/next"})
    transport.add({"value": page2})
    assert qs.count() == 4
    counted = transport.requests[2].params
    assert counted["$select"] == "id,subject" and counted["$top"] == "1000" and "$count" not in counted

    transport.add({"value": page1, "@odata.nextLink": "https://graph.microsoft.com/v1.0/next"})
    transport.add({"value": page2})
    assert qs[1:].count() == 3

    transport.add({"value": [msg(2, "BOX")]})
    assert qs.exists() is False
    transport.add({"value": [msg(2, "BOX"), msg(3, "Box 2")]})
    assert qs.exists() is True
    assert transport.pending == 0


def test_values_list_fetches_the_checked_field_too(account, transport):
    transport.add({"value": [msg(1, "Box", isRead=True), msg(2, "BOX", isRead=False)]})
    rows = list(account.inbox.filter(subject__contains="Box").values_list("is_read", flat=True))
    assert rows == [True]
    assert transport.requests[0].params["$select"] == "isRead,subject,changeKey"


def test_get_with_a_check(account, transport):
    transport.add({"value": [msg(1, "BOX"), msg(2, "Box")]})
    assert account.inbox.get(subject__contains="Box").id == "m2"


def test_calendar_items_take_the_same_lookups(account, transport):
    """Graph's /events refuses not(...) (500) and categories/any() (400): exclude(categories=...) is
    checked here, exclude(subject=...) becomes subject ne ..."""
    transport.add({"value": [
        {"id": "e1", "subject": "Team sync", "categories": ["Blue"]},
        {"id": "e2", "subject": "TEAM", "categories": []},
        {"id": "e3", "subject": "Team review", "categories": ["red"]},
    ]})
    found = list(account.calendar.filter(subject__contains="Team").exclude(categories="Red"))
    assert [e.id for e in found] == ["e1"]
    params = transport.requests[0].params
    assert params["$filter"] == "contains(subject,'Team')"
    assert transport.requests[0].path.endswith("/calendar/events")


def test_calendar_negations_without_not(account, transport):
    for _ in range(3):
        transport.add({"value": []})
    list(account.calendar.exclude(subject="Standup"))
    list(account.calendar.filter(~Q(subject="A") | Q(importance="High")))
    list(account.calendar.filter(categories__exists=True, subject__startswith="T"))
    assert [r.params.get("$filter") for r in transport.requests] == [
        "subject ne 'Standup'",
        "(subject ne 'A' or importance eq 'high')",
        "startswith(subject,'T')",  # categories/any() is refused by /events: checked here
    ]
    with pytest.raises(errors.UnsupportedQuery, match="body"):
        list(account.calendar.filter(body__contains="agenda"))
