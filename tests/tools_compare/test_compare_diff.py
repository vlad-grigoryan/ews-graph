"""The diff logic and the report (tools/compare_ews/diffing.py). Offline."""

import pytest
from tools.compare_ews.diffing import (
    COUNT,
    ERROR,
    FIELD,
    ITEM_ERROR,
    MISSING_IN_EWSGRAPH,
    MISSING_IN_EXCHANGELIB,
    ORDER,
    SideResult,
    compare_step,
    format_report,
    same_value,
)
from tools.compare_ews.normalize import FolderSet, ItemSet
from tools.compare_ews.scenarios import Ref, Step

ITEMS = Step("s", "items", order_by=("-datetime_received",), only=("subject", "is_read", "datetime_received"))


def items(*rows, notes=(), errors=()):
    """rows: (key, subject, is_read, received) in the order the library returned them."""
    result = ItemSet(notes=list(notes), errors=list(errors))
    for key, subject, is_read, received in rows:
        result.records[key] = {"subject": subject, "is_read": is_read, "datetime_received": received}
        result.order.append(key)
    return result


T1, T2, T3 = "2026-11-09T12:00:00Z", "2026-11-09T11:00:00Z", "2026-11-09T10:00:00Z"
A = ("<a@x>", "A", False, T1)
B = ("<b@x>", "B", True, T2)
C = ("<c@x>", "C", True, T3)


def run(step, left, right):
    return compare_step(step, SideResult(left), SideResult(right))


def kinds(outcome):
    return [d.kind for d in outcome.differences]


def test_equal_items_have_no_differences():
    outcome = run(ITEMS, items(A, B, C), items(A, B, C))
    assert outcome.same and outcome.summary() == "3 items on both sides" and not outcome.notes


def test_missing_on_either_side():
    outcome = run(ITEMS, items(A, B), items(B, C))
    assert kinds(outcome) == [MISSING_IN_EWSGRAPH, MISSING_IN_EXCHANGELIB]
    missing_eg, missing_el = outcome.differences
    assert missing_eg.key == "<a@x>" and "subject='A'" in missing_eg.describe()
    assert missing_el.key == "<c@x>" and missing_el.describe().startswith("missing in exchangelib: <c@x>")


def test_field_mismatch_names_field_key_and_both_values():
    outcome = run(ITEMS, items(A, B), items(A, ("<b@x>", "B", False, T2)))
    (diff,) = outcome.differences
    assert (diff.kind, diff.key, diff.field, diff.exchangelib, diff.ewsgraph) == (
        FIELD,
        "<b@x>",
        "is_read",
        True,
        False,
    )
    assert diff.describe() == "is_read of <b@x>: exchangelib True, ewsgraph False"


def test_none_and_false_differ_and_true_is_not_one():
    assert not same_value(None, False)
    assert not same_value(True, 1)
    assert not same_value([True], [1])
    assert same_value(["a", None], ["a", None])
    outcome = run(ITEMS, items(("<a@x>", "A", None, T1)), items(("<a@x>", "A", False, T1)))
    assert kinds(outcome) == [FIELD]


def test_only_the_step_fields_are_compared():
    step = Step("s", "items", only=("subject",))
    left, right = items(("<a@x>", "A", False, T1)), items(("<a@x>", "A", None, T2))
    assert run(step, left, right).same


def test_order_difference_is_reported():
    outcome = run(ITEMS, items(A, B, C), items(A, C, B))
    assert kinds(outcome) == [ORDER]
    assert "common item 2" in outcome.differences[0].describe()


def test_ties_on_the_sort_value_may_come_in_any_order():
    b_tied = ("<b@x>", "B", True, T1)  # same datetime_received as A
    outcome = run(ITEMS, items(A, b_tied, C), items(b_tied, A, C))
    assert outcome.same


def test_order_is_not_checked_without_order_by():
    step = Step("s", "items", only=("subject",))
    assert run(step, items(A, B), items(B, A)).same


def test_tie_at_the_cut_off_adds_a_note():
    step = Step(
        "s", "items", order_by=("-datetime_received",), only=("subject", "datetime_received"), limit=2
    )
    b_tied, c_tied = ("<b@x>", "B", True, T2), ("<c@x>", "C", True, T2)
    outcome = run(step, items(A, b_tied), items(A, c_tied))
    assert kinds(outcome) == [MISSING_IN_EWSGRAPH, MISSING_IN_EXCHANGELIB]
    assert any("cut-off" in note for note in outcome.notes)


def test_no_tie_note_when_the_missing_item_is_not_at_the_cut_off():
    step = Step(
        "s", "items", order_by=("-datetime_received",), only=("subject", "datetime_received"), limit=2
    )
    outcome = run(step, items(A, B), items(C, B))
    assert not any("cut-off" in note for note in outcome.notes)


def test_item_errors_and_side_notes_are_reported():
    outcome = run(ITEMS, items(A, errors=["ErrorItemNotFound: gone"], notes=["dup"]), items(A))
    assert kinds(outcome) == [ITEM_ERROR]
    assert "exchangelib returned an error instead of an item" in outcome.differences[0].describe()
    assert outcome.notes == ["exchangelib: dup"]


def test_both_empty_is_same_with_a_note_and_a_hint_for_ref_filters():
    step = Step("s", "items", filters={"sender": Ref("sender")})
    outcome = run(step, items(), items())
    assert outcome.same
    assert "checks nothing" in outcome.notes[0] and "--sender" in outcome.notes[0]


def test_an_error_on_one_side_is_a_difference_and_stops_the_comparison():
    outcome = compare_step(ITEMS, SideResult(items(A)), SideResult(error="UnsupportedQuery: no"))
    assert kinds(outcome) == [ERROR]
    assert outcome.differences[0].describe() == "ewsgraph failed: UnsupportedQuery: no"
    assert outcome.summary() == "could not compare"


def test_errors_on_both_sides_are_both_listed():
    outcome = compare_step(ITEMS, SideResult(error="X: a"), SideResult(error="Y: b"))
    assert [d.describe() for d in outcome.differences] == [
        "exchangelib failed: X: a",
        "ewsgraph failed: Y: b",
    ]


@pytest.mark.parametrize(("left", "right", "same"), [(5, 5, True), (5, 4, False), (0, 0, True)])
def test_counts(left, right, same):
    outcome = run(Step("c", "count"), left, right)
    assert outcome.same is same
    if not same:
        assert kinds(outcome) == [COUNT]
        assert outcome.differences[0].describe() == f"count: exchangelib {left}, ewsgraph {right}"
        assert outcome.summary() == "the counts differ"
    else:
        assert outcome.summary() == f"count {left}"


def folders(rows, classes=None):
    result = FolderSet()
    for name, total in rows:
        result.records[name] = {"total_count": total}
        result.classes[name] = (classes or {}).get(name)
    return result


FOLDERS = Step("f", "folders", folder="msg_folder_root", compare=("total_count",))


def test_folders_skip_non_mail_folders_on_both_sides_with_a_note():
    left = folders(
        [("Inbox", 3), ("Calendar", 1), ("Contacts", 0)],
        {"Inbox": "IPF.Note", "Calendar": "IPF.Appointment", "Contacts": "IPF.Contact"},
    )
    right = folders([("Inbox", 3), ("Calendar", 1)])  # ewsgraph: no folder_class
    outcome = run(FOLDERS, left, right)
    assert outcome.same
    assert outcome.notes == [
        "not compared, not mail folders by folder_class: Calendar (IPF.Appointment), Contacts (IPF.Contact)"
    ]


def test_folder_differences():
    left = folders([("Inbox", 3), ("Archive", 0)], {"Inbox": "IPF.Note", "Archive": "IPF.Note"})
    right = folders([("Inbox", 4), ("Hidden", 0)])
    outcome = run(FOLDERS, left, right)
    assert sorted(kinds(outcome)) == sorted([MISSING_IN_EWSGRAPH, MISSING_IN_EXCHANGELIB, FIELD])
    field = next(d for d in outcome.differences if d.kind == FIELD)
    assert (field.key, field.exchangelib, field.ewsgraph) == ("Inbox", 3, 4)


def test_report_lists_steps_differences_notes_and_the_result():
    same = run(ITEMS, items(A), items(A))
    different = run(Step("unread", "items", only=("subject",)), items(A, notes=["n1"]), items())
    report = format_report([same, different], mailbox="user@x.com", params={"sender": "boss@x.com"})
    lines = report.splitlines()
    assert lines[0] == "exchangelib (EWS) vs ewsgraph (Microsoft Graph), mailbox user@x.com"
    assert "run parameters: sender=boss@x.com" in lines
    assert "[same] s: 1 items on both sides" in lines
    assert "[DIFF] unread: exchangelib 1 items, ewsgraph 0 items; 1 difference" in lines
    assert "         missing in ewsgraph: <a@x> (subject='A', received 2026-11-09T12:00:00Z)" in lines
    assert "       note: exchangelib: n1" in lines
    assert lines[-1] == "Result: 1 of 2 steps differ, 1 difference in total."


def test_report_all_same_and_cap_per_step():
    many = run(
        Step("m", "items", only=("subject",)),
        items(*[(f"<{i}@x>", "s", None, T1) for i in range(5)]),
        items(),
    )
    report = format_report([many], mailbox="u@x", params={}, max_per_step=2)
    assert "         ... and 3 more" in report
    assert format_report([run(ITEMS, items(A), items(A))], mailbox="u@x", params={}).endswith(
        "Result: all 1 steps are the same."
    )
