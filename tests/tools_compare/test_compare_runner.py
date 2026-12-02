"""The scenario runner (tools/compare_ews/compare.py + scenarios.py) with fake accounts. Offline.

The last tests run the real ewsgraph Account on ewsgraph.testing.MockTransport, so the scenario is
also checked against the Graph requests ewsgraph actually builds.
"""

import datetime as dt

import pytest
from compare_fakes import FakeAccount, dataset
from tools.compare_ews.compare import build_queryset, run_scenario, run_side
from tools.compare_ews.diffing import ERROR, FIELD, MISSING_IN_EWSGRAPH
from tools.compare_ews.scenarios import (
    DEFAULT_SCENARIO,
    FOLDER_FIELDS,
    ITEM_FIELDS,
    Ref,
    Step,
    select_steps,
    validate_scenario,
)

from ewsgraph import Account, Configuration
from ewsgraph.errors import UnsupportedQuery
from ewsgraph.testing import MockTransport

PARAMS = {
    "mailbox": "user@example.com",
    "sender": "boss@example.com",
    "calendar_start": dt.datetime(2026, 11, 1, tzinfo=dt.timezone.utc),
    "calendar_end": dt.datetime(2026, 12, 1, tzinfo=dt.timezone.utc),
}
# The mock-transport tests below queue Graph responses for these steps. The content step
# (inbox_details_latest_50: bodies, attachments) is covered by test_compare_details.py and the live run.
# the mailbox steps the mock-transport tests have responses for (no details, no calendar, no meetings)
# (no folder tree and no contains/exclude steps either: tests/folders and tests/query cover those)
FILTER_STEPS = ("inbox_subject_", "inbox_exclude_", "inbox_categories_", "inbox_body_", "inbox_not_",
                "calendar_contains_", "inbox_search_")
LIST_STEPS = tuple(
    s for s in DEFAULT_SCENARIO
    if s.name not in ("inbox_details_latest_50", "inbox_meeting_messages", "inbox_text_body_latest_50",
                      "inbox_only_text_body", "inbox_headers_latest_50", "inbox_only_headers",
                      "inbox_ids_latest_50", "msg_folder_root_children_ids")
    and s.folder not in ("calendar", "contacts", "tasks")
    and s.kind not in ("oof", "rooms", "directory", "rules")
    and s.listing == "children" and s.kind != "tree" and not s.name.startswith(FILTER_STEPS)
)
READ_CALLS = {"all", "filter", "exclude", "order_by", "only", "count", "slice", "children", "view", "rooms",
              "walk", "glob", "tree", "/", "free_busy", "oof_settings", "resolve_names", "expand_dl", "rules"}


def outcomes_by_name(outcomes):
    return {o.step.name: o for o in outcomes}


def test_default_scenario_on_equal_mailboxes_is_all_same():
    left, right = FakeAccount("exchangelib"), FakeAccount("ewsgraph")
    outcomes = outcomes_by_name(run_scenario(DEFAULT_SCENARIO, left, right, PARAMS))
    assert [o.step.name for o in outcomes.values()] == [s.name for s in DEFAULT_SCENARIO]
    assert all(o.same for o in outcomes.values()), [
        d.describe() for o in outcomes.values() for d in o.differences
    ]
    assert outcomes["inbox_latest_50"].summary() == "6 items on both sides"
    assert outcomes["inbox_unread_latest_50"].summary() == "4 items on both sides"
    assert outcomes["inbox_from_sender_latest_50"].summary() == "3 items on both sides"
    assert outcomes["inbox_count"].summary() == "count 6"
    assert outcomes["inbox_unread_count"].summary() == "count 4"
    assert outcomes["inbox_from_sender_count"].summary() == "count 3"
    assert outcomes["msg_folder_root_children"].summary() == "3 mail folders on both sides"
    # walk: Inbox, Sent Items, ewsgraph-tree and its 4 subfolders; Calendar/Team and Contacts skipped
    assert outcomes["msg_folder_root_walk"].summary() == "7 mail folders on both sides"
    assert "Calendar/Team (IPF.Appointment)" in " ".join(outcomes["msg_folder_root_walk"].notes)
    assert outcomes["tree_glob_two_levels"].summary() == "2 mail folders on both sides"  # 2026, archive
    # **/*a*: ewsgraph-tree and archive (Calendar, Team, Contacts are skipped)
    assert outcomes["tree_glob_any_depth"].summary() == "2 mail folders on both sides"
    assert outcomes["tree_text"].summary() == "the same tree, 5 folders"
    assert "Calendar (IPF.Appointment)" in outcomes["msg_folder_root_children"].notes[0]


def test_the_runner_only_reads():
    left, right = FakeAccount("exchangelib"), FakeAccount("ewsgraph")
    run_scenario(DEFAULT_SCENARIO, left, right, PARAMS)
    for account in (left, right):
        assert account.violations == []
        assert {call[0] for call in account.calls} <= READ_CALLS


def test_both_sides_get_the_same_calls_and_refs_are_resolved():
    left, right = FakeAccount("exchangelib"), FakeAccount("ewsgraph")
    run_scenario(DEFAULT_SCENARIO, left, right, PARAMS)
    assert left.calls == right.calls
    assert ("filter", {"sender": "boss@example.com"}) in left.calls
    assert ("only", ("message_id", "subject", "sender", "datetime_received")) in left.calls
    assert ("slice", None, 50) in left.calls


def test_differences_are_found_per_step():
    rows = dataset()
    rows[1] = dict(rows[1], is_read=True)  # read on the Graph side only
    del rows[2]  # missing on the Graph side
    outcomes = outcomes_by_name(
        run_scenario(DEFAULT_SCENARIO, FakeAccount("exchangelib"), FakeAccount("ewsgraph", rows), PARAMS)
    )
    latest = outcomes["inbox_latest_50"]
    assert {(d.kind, d.key, d.field) for d in latest.differences} == {
        (FIELD, "<m1@example.com>", "is_read"),
        (MISSING_IN_EWSGRAPH, "<m2@example.com>", None),
    }
    assert not outcomes["inbox_count"].same and not outcomes["inbox_unread_count"].same
    assert (
        outcomes["inbox_only_fields"].differences[0].kind == MISSING_IN_EWSGRAPH
    )  # is_read is not compared there
    assert outcomes["msg_folder_root_children"].same


def test_an_error_on_one_side_is_reported_and_the_run_goes_on():
    right = FakeAccount("ewsgraph")

    def refuse(**kwargs):
        raise UnsupportedQuery("sender filter refused", reason="test", replacement="none")

    right.inbox.all = lambda: type("QS", (), {"filter": staticmethod(refuse)})()
    outcomes = outcomes_by_name(run_scenario(DEFAULT_SCENARIO, FakeAccount("exchangelib"), right, PARAMS))
    unread = outcomes["inbox_unread_latest_50"]
    assert [d.kind for d in unread.differences] == [ERROR]
    assert (
        unread.differences[0]
        .describe()
        .startswith("ewsgraph failed: UnsupportedQuery: sender filter refused")
    )
    assert outcomes["msg_folder_root_children"].same


def test_an_unknown_run_parameter_is_a_step_error():
    step = Step("x", "items", filters={"sender": Ref("nobody")})
    result = run_side(FakeAccount("exchangelib"), step, PARAMS)
    assert result.value is None and "nobody" in result.error


def test_build_queryset_applies_parts_in_exchangelib_order():
    account = FakeAccount("ewsgraph")
    step = Step("x", "items", filters={"is_read": False}, order_by=("-datetime_received",), only=("subject",))
    build_queryset(account, step, PARAMS)
    assert [c[0] for c in account.calls] == ["all", "filter", "order_by", "only"]


def test_build_queryset_passes_the_query_string_alone():
    account = FakeAccount("ewsgraph")
    build_queryset(account, Step("x", "items", search="subject:a", order_by=("subject",)), PARAMS)
    assert [c[0] for c in account.calls] == ["all", "filter", "order_by"]
    assert account.calls[1] == ("filter", "subject:a")


# --- scenario validation -------------------------------------------------------------------------


@pytest.mark.parametrize(
    "kwargs",
    [
        {"name": "", "kind": "items"},
        {"name": "x", "kind": "delete"},
        {"name": "x", "kind": "items", "folder": "archive_root"},
        {"name": "x", "kind": "items", "folder": "save"},
        {"name": "x", "kind": "count", "limit": 5},
        {"name": "x", "kind": "count", "order_by": ("-datetime_received",)},
        {"name": "x", "kind": "folders", "folder": "msg_folder_root", "filters": {"is_read": True}},
        {"name": "x", "kind": "items", "limit": -1},
        {"name": "x", "kind": "items", "only": "subject"},
        {"name": "x", "kind": "items", "search": ""},
        {"name": "x", "kind": "items", "search": "a", "filters": {"is_read": True}},
        {"name": "x", "kind": "count", "search": "a", "folder": "calendar"},
        {"name": "x", "kind": "folders", "search": "a"},
    ],
)
def test_invalid_steps_are_refused(kwargs):
    with pytest.raises(ValueError):
        Step(**kwargs)


def test_scenario_names_are_unique_and_selectable():
    with pytest.raises(ValueError):
        validate_scenario([Step("a", "count"), Step("a", "count")])
    with pytest.raises(ValueError):
        validate_scenario([])
    picked = select_steps(DEFAULT_SCENARIO, ["inbox_count", "inbox_latest_50"])
    assert [s.name for s in picked] == ["inbox_latest_50", "inbox_count"]  # scenario order
    with pytest.raises(KeyError, match="nope"):
        select_steps(DEFAULT_SCENARIO, ["nope"])


def test_step_fields():
    assert Step("a", "items").fields == ITEM_FIELDS
    assert Step("a", "items", only=("subject",), order_by=("-datetime_sent",)).fields == (
        "subject",
        "datetime_sent",
    )
    assert Step("a", "items", only=("message_id", "subject")).fields == ("subject",)
    assert Step("a", "items", only=("subject",)).query_only == ("message_id", "subject")
    assert Step("a", "items", compare=("is_read",)).fields == ("is_read",)
    assert Step("a", "folders", folder="msg_folder_root").fields == FOLDER_FIELDS
    assert Step("a", "count").fields == ()


def test_default_scenario_covers_the_brief():
    steps = {s.name: s for s in DEFAULT_SCENARIO}
    latest = steps["inbox_latest_50"]
    assert (latest.folder, latest.order_by, latest.limit) == ("inbox", ("-datetime_received",), 50)
    assert any(s.filters.get("is_read") is False for s in DEFAULT_SCENARIO)
    assert any(isinstance(s.filters.get("sender"), Ref) for s in DEFAULT_SCENARIO)
    assert any(s.only is not None for s in DEFAULT_SCENARIO)
    assert any(s.exclude for s in DEFAULT_SCENARIO)
    kinds = {"items", "count", "folders", "tree", "freebusy", "oof", "rooms", "directory", "rules"}
    assert {s.kind for s in DEFAULT_SCENARIO} == kinds
    assert {s.listing for s in DEFAULT_SCENARIO} == {"children", "walk", "glob"}
    assert steps["msg_folder_root_children"].folder == "msg_folder_root"


# --- the real ewsgraph Account on MockTransport ---------------------------------------------------


def _iso(value):
    return value.strftime("%Y-%m-%dT%H:%M:%SZ")


def graph_message(row, select=None):
    data = {
        "id": "AAMk-" + row["message_id"],
        "internetMessageId": row["message_id"],
        "subject": row["subject"],
        "sender": {"emailAddress": {"name": "Display Name", "address": row["sender"]}},
        "from": {"emailAddress": {"name": "Display Name", "address": row["author"]}},
        "isRead": row["is_read"],
        "receivedDateTime": _iso(row["datetime_received"]),
        "sentDateTime": _iso(row["datetime_sent"]),
        "hasAttachments": row["has_attachments"],
    }
    if select is not None:
        data = {k: v for k, v in data.items() if k == "id" or k in select}
    return data


def graph_account(rows):
    transport = MockTransport()
    unread = [r for r in rows if not r["is_read"]]
    from_boss = [r for r in rows if r["sender"] == "boss@example.com"]
    only = ("internetMessageId", "subject", "sender", "receivedDateTime")
    transport.add({"value": [graph_message(r) for r in rows]})
    transport.add({"value": [graph_message(r) for r in unread]})
    transport.add({"value": [graph_message(r) for r in from_boss]})
    transport.add({"value": [graph_message(r, only) for r in rows]})
    for subset in (rows, unread, from_boss):
        transport.add({"@odata.count": len(subset), "value": [{"id": "x"}]})
    transport.add(
        {
            "value": [
                {
                    "id": "f1",
                    "displayName": "Inbox",
                    "totalItemCount": 6,
                    "unreadItemCount": 4,
                    "childFolderCount": 0,
                },
                {
                    "id": "f2",
                    "displayName": "Sent Items",
                    "totalItemCount": 2,
                    "unreadItemCount": 0,
                    "childFolderCount": 0,
                },
                {
                    "id": "f3",
                    "displayName": "ewsgraph-tree",
                    "totalItemCount": 0,
                    "unreadItemCount": 0,
                    "childFolderCount": 2,
                },
            ]
        }
    )
    account = Account("user@example.com", config=Configuration(transport=transport))
    return account, transport


def test_default_scenario_against_real_ewsgraph_on_mock_transport():
    account, transport = graph_account(dataset())
    outcomes = run_scenario(LIST_STEPS, FakeAccount("exchangelib"), account, PARAMS)
    assert all(o.same for o in outcomes), [d.describe() for o in outcomes for d in o.differences]
    assert transport.pending == 0


def test_the_graph_requests_ewsgraph_builds_for_the_scenario():
    account, transport = graph_account(dataset())
    run_scenario(LIST_STEPS, FakeAccount("exchangelib"), account, PARAMS)
    requests = transport.requests
    assert {r.method for r in requests} == {"GET"}
    inbox = "/users/user@example.com/mailFolders/inbox/messages"
    assert [r.path for r in requests[:7]] == [inbox] * 7
    assert requests[7].path == "/users/user@example.com/mailFolders/msgfolderroot/childFolders"
    floor = "receivedDateTime ge 1601-01-01T00:00:00Z"
    latest, unread, sender, only, count_all, count_unread, count_sender = (r.params for r in requests[:7])
    assert (
        latest["$orderby"] == "receivedDateTime desc" and latest["$top"] == "50" and "$filter" not in latest
    )
    assert unread["$filter"] == f"{floor} and isRead eq false"
    assert sender["$filter"] == f"{floor} and sender/emailAddress/address eq 'boss@example.com'"
    assert only["$select"] == "internetMessageId,subject,sender,receivedDateTime,changeKey"
    assert count_all["$count"] == "true" and "$filter" not in count_all
    assert count_unread["$filter"] == "isRead eq false"
    assert count_sender["$filter"] == "sender/emailAddress/address eq 'boss@example.com'"


def test_a_graph_side_difference_shows_up_against_real_ewsgraph():
    rows = dataset()
    rows[0] = dict(rows[0], subject="Changed")
    account, _ = graph_account(rows)
    outcomes = outcomes_by_name(run_scenario(LIST_STEPS, FakeAccount("exchangelib"), account, PARAMS))
    (diff,) = outcomes["inbox_latest_50"].differences
    assert (diff.field, diff.exchangelib, diff.ewsgraph) == ("subject", "Subject 0", "Changed")
