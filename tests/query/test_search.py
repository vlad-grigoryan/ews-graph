"""filter("query string"): exchangelib's QueryString (AQS) as Graph's $search (KQL).

Checked against EWS on the test tenant 12.11.2026 (scratchpad probe_search*.py; tools/compare_ews
search steps): the same messages in the same order. Graph refuses $filter, $orderby and $skip next
to $search and ignores $count, so order_by(), slices and count() are done here; Graph stops at 1 000
results, and a query that needs more fails instead of being cut.
"""

from __future__ import annotations

import pytest

from ewsgraph import Q, errors
from ewsgraph.query import SEARCH_LIMIT
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

INBOX = f"/users/{MAILBOX}/mailFolders/inbox/messages"


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def msg(n, subject=None, **extra):
    return {"id": f"m{n}", "subject": subject, **extra}


def page(*rows, next_link=None):
    body = {"value": list(rows)}
    if next_link:
        body["@odata.nextLink"] = next_link
    return body


def subjects(qs):
    return [m.subject for m in qs]


# --- what goes to Graph --------------------------------------------------------------------------


def test_a_query_string_is_sent_as_search(account, transport):
    transport.add(page(msg(1, "Invoice"), msg(2, "RE: invoice")))
    assert subjects(account.inbox.filter("subject:invoice")) == ["Invoice", "RE: invoice"]
    request = transport.requests[0]
    assert request.path == INBOX
    assert request.params["$search"] == '"subject:invoice"'
    assert request.params["$top"] == "100"
    assert "subject" in request.params["$select"].split(",")
    assert not {"$filter", "$orderby", "$skip", "$count"} & set(request.params)


@pytest.mark.parametrize(
    "text,sent",
    [
        ('subject:"Plain text"', r'"subject:\"Plain text\""'),  # Graph: escape " with a backslash
        ("a\\b", r'"a\\b"'),
        ("from:bob OR from:ann", '"from:bob OR from:ann"'),
        ("отчёт", '"отчёт"'),
        ("   ", '"   "'),  # EWS and Graph: every message
    ],
)
def test_the_query_string_is_quoted(account, transport, text, sent):
    transport.add(page())
    list(account.inbox.filter(text))
    assert transport.requests[0].params["$search"] == sent


def test_pages_are_followed(account, transport):
    transport.add(page(msg(1, "a"), next_link="https://graph/next?$skiptoken=x"))
    transport.add(page(msg(2, "b")))
    assert subjects(account.inbox.filter("x")) == ["a", "b"]
    assert transport.requests[1].path == "https://graph/next?$skiptoken=x"


@pytest.mark.parametrize(
    "make", [lambda: Q("x"), lambda: Q(Q("x")), lambda: Q("x") & Q(), lambda: Q() | Q("x")]
)
def test_q_carries_the_query_string(account, transport, make):
    transport.add(page())
    list(account.inbox.filter(make()))
    assert transport.requests[0].params["$search"] == '"x"'


def test_only_values_list_and_get(account, transport):
    transport.add(page(msg(1, "a"), msg(2, "b")))
    assert list(account.inbox.filter("x").values_list("subject", flat=True)) == ["a", "b"]
    assert transport.requests[0].params["$select"] == "subject,changeKey"
    transport.add(page(msg(1, "only one")))
    assert account.inbox.get('subject:"only one"').subject == "only one"
    assert transport.requests[1].params["$top"] == "2"
    transport.add(page())
    with pytest.raises(errors.DoesNotExist):
        account.inbox.get("nothing")


# --- slices, order_by() and count() here ---------------------------------------------------------


def test_a_slice_is_cut_here(account, transport):
    transport.add(page(*(msg(n, f"S{n}") for n in range(6))))
    assert subjects(account.inbox.filter("x")[2:4]) == ["S2", "S3"]
    params = transport.requests[0].params
    assert params["$top"] == "4" and "$skip" not in params


def test_an_empty_slice_sends_nothing(account, transport):
    assert list(account.inbox.filter("x")[3:3]) == []
    assert account.inbox.filter("x")[3:3].count() == 0
    assert not transport.requests


def test_exists(account, transport):
    transport.add(page(msg(1, "a")))
    assert account.inbox.filter("x").exists()
    assert transport.requests[0].params["$top"] == "1"
    transport.add(page())
    assert not account.inbox.filter("y").exists()


def rows_for_sorting():
    return page(
        msg(1, "beta", importance="high", isRead=True),
        msg(2, "Alpha", importance="low", isRead=False),
        msg(3, None, importance="normal", isRead=True),
        msg(4, "alpha 2", importance="high", isRead=False),
    )


@pytest.mark.parametrize(
    "order,expected",
    [
        (("subject",), [None, "Alpha", "alpha 2", "beta"]),  # case ignored, None first (as EWS)
        (("-subject",), ["beta", "alpha 2", "Alpha", None]),
        (("importance",), ["Alpha", None, "alpha 2", "beta"]),  # Low, Normal, High; ties oldest first
        (("-importance", "subject"), ["alpha 2", "beta", None, "Alpha"]),
        (("is_read", "-subject"), ["alpha 2", "Alpha", "beta", None]),
    ],
)
def test_order_by_is_done_here(account, transport, order, expected):
    transport.add(rows_for_sorting())
    assert subjects(account.inbox.filter("x").order_by(*order)) == expected
    params = transport.requests[0].params
    assert "$orderby" not in params and params["$top"] == "100"


@pytest.mark.parametrize(
    "order,expected",
    [
        ("subject", ["Budget", "FW: Budget", "meeting", "RE: Meeting", "Q4: plan"]),
        ("-subject", ["Q4: plan", "RE: Meeting", "meeting", "FW: Budget", "Budget"]),
    ],
)
def test_subjects_sort_without_their_prefix(account, transport, order, expected):
    """Exchange sorts PidTagNormalizedSubject: "FW: X" next to "X" (test tenant 12.11.2026). A prefix
    is one to three letters, a colon and a space, so "Q4: " is part of the subject."""
    newest_first = page(msg(1, "RE: Meeting"), msg(2, "FW: Budget"), msg(3, "Q4: plan"), msg(4, "meeting"),
                        msg(5, "Budget"))
    transport.add(newest_first)
    assert subjects(account.inbox.filter("x").order_by(order)) == expected


@pytest.mark.parametrize(
    "order,expected",
    [
        (("datetime_received",), ["a", "b", "c"]),  # the exact reverse of the server's order
        (("-datetime_received",), ["c", "b", "a"]),  # the server's order
        (("-datetime_received", "subject"), ["a", "b", "c"]),
    ],
)
def test_ties_are_ordered_as_ews_does(account, transport, order, expected):
    """Ties follow the server's order (newest first) when the first field is descending, and its
    reverse when ascending: messages received in the same second on the test tenant 12.11.2026."""
    same_second = "2026-11-11T04:51:04Z"
    transport.add(page(*(msg(n, s, receivedDateTime=same_second) for n, s in enumerate("cba"))))
    assert subjects(account.inbox.filter("x").order_by(*order)) == expected


def test_order_by_then_a_slice(account, transport):
    transport.add(rows_for_sorting())
    assert subjects(account.inbox.filter("x").order_by("subject")[1:3]) == ["Alpha", "alpha 2"]


def test_order_by_reads_every_page_first(account, transport):
    transport.add(page(msg(1, "b"), next_link="https://graph/next"))
    transport.add(page(msg(2, "a")))
    assert subjects(account.inbox.filter("x").order_by("subject")[:1]) == ["a"]
    assert len(transport.requests) == 2


def test_order_by_with_only_selects_the_ordered_field(account, transport):
    transport.add(page())
    list(account.inbox.filter("x").order_by("-datetime_received").only("subject"))
    assert transport.requests[0].params["$select"].split(",") == ["subject", "receivedDateTime", "changeKey"]


def test_order_by_an_unsortable_field_is_refused(account, transport):
    with pytest.raises(errors.UnsupportedQuery):
        list(account.inbox.filter("x").order_by("body"))
    assert not transport.requests


def test_count_counts_the_ids(account, transport):
    transport.add(page(msg(1), msg(2), msg(3)))
    assert account.inbox.filter("x").count() == 3
    params = transport.requests[0].params
    assert params["$select"] == "id" and params["$top"] == "1000"
    assert params["$search"] == '"x"' and "$count" not in params
    transport.add(page(msg(1), msg(2), msg(3)))
    assert account.inbox.filter("x")[1:].count() == 2
    transport.add(page(msg(1), msg(2), msg(3)))
    assert account.inbox.filter("x")[:2].count() == 2


# --- Graph's 1 000 -------------------------------------------------------------------------------


def full_page():
    return page(*(msg(n, f"S{n}") for n in range(SEARCH_LIMIT)))


def test_more_than_graph_returns_fails_instead_of_cutting(account, transport):
    transport.add(full_page())
    found = []
    with pytest.raises(errors.UnsupportedQuery, match="at most 1000") as exc:
        for item in account.inbox.filter("x"):
            found.append(item)
    assert len(found) == SEARCH_LIMIT  # what Graph gave, then the error instead of a silent end
    assert exc.value.replacement


def test_a_slice_within_graphs_limit_is_fine(account, transport):
    transport.add(full_page())
    assert len(list(account.inbox.filter("x")[:SEARCH_LIMIT])) == SEARCH_LIMIT
    transport.add(page(*(msg(n) for n in range(SEARCH_LIMIT - 1))))
    assert len(list(account.inbox.filter("x"))) == SEARCH_LIMIT - 1


@pytest.mark.parametrize(
    "run",
    [
        lambda qs: qs.count(),
        lambda qs: list(qs.order_by("subject")[:5]),  # sorting a cut set would give wrong first items
        lambda qs: list(qs[10:SEARCH_LIMIT + 1]),
    ],
)
def test_count_order_by_and_long_slices_over_the_limit_fail(account, transport, run):
    transport.add(full_page())
    with pytest.raises(errors.UnsupportedQuery, match="at most 1000"):
        run(account.inbox.filter("x"))


def test_a_slice_starting_past_the_limit_fails_before_any_request(account, transport):
    with pytest.raises(errors.UnsupportedQuery):
        list(account.inbox.filter("x")[SEARCH_LIMIT:])
    with pytest.raises(errors.UnsupportedQuery):
        account.inbox.filter("x")[SEARCH_LIMIT:].count()
    assert not transport.requests


# --- what exchangelib refuses as well ------------------------------------------------------------


@pytest.mark.parametrize(
    "build",
    [
        lambda f: f.filter("x").filter(subject="a"),
        lambda f: f.filter(subject="a").filter("x"),
        lambda f: f.filter("x").filter("y"),
        lambda f: f.filter("x").exclude(subject="a"),
        lambda f: f.filter(Q("x") & Q(subject="a")),
        lambda f: f.filter(Q("x") | Q("y")),
        lambda f: f.filter(Q("x"), subject="a"),
        lambda f: f.filter(Q("x"), Q("y")),
    ],
)
def test_a_query_string_cannot_be_combined(account, transport, build):
    with pytest.raises(errors.InvalidQuery, match="cannot be combined") as exc:
        build(account.inbox)
    assert isinstance(exc.value, ValueError)  # exchangelib raises ValueError
    assert not transport.requests


@pytest.mark.parametrize("build", [lambda f: f.exclude("x"), lambda f: f.filter(~Q("x"))])
def test_a_query_string_cannot_be_negated(account, transport, build):
    with pytest.raises(errors.InvalidQuery, match="NOT"):
        build(account.inbox)
    assert not transport.requests


def test_an_empty_query_string_is_refused(account, transport):
    with pytest.raises(errors.InvalidQuery):
        account.inbox.filter("")
    assert not transport.requests


def test_a_query_string_next_to_keywords_is_a_type_error(account):
    with pytest.raises(TypeError, match="must be of type"):  # exchangelib's TypeError
        account.inbox.filter("x", subject="a")


def test_calendar_search_is_refused_before_any_request(account, transport):
    with pytest.raises(errors.UnsupportedQuery, match="SearchEvents") as exc:
        account.calendar.filter("subject:standup")
    assert exc.value.replacement
    assert not transport.requests
