"""Inbox rules (account.rules, create_rule, set_rule, delete_rule) on Graph's messageRules, offline."""

from __future__ import annotations

import pytest

from ewsgraph import errors
from ewsgraph.folders import Folder
from ewsgraph.properties import (
    Actions,
    Address,
    Conditions,
    Exceptions,
    FolderId,
    MoveToFolder,
    Rule,
    WithinSizeRange,
)
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import MAILBOX, make_account

RULES = f"/users/{MAILBOX}/mailFolders/inbox/messageRules"

GRAPH_RULE = {
    "id": "AQAAAJ5dZqA=",
    "displayName": "From boss",
    "sequence": 2,
    "isEnabled": True,
    "hasError": False,
    "isReadOnly": False,
    "conditions": {
        "fromAddresses": [{"emailAddress": {"name": "Boss", "address": "boss@example.com"}}],
        "subjectContains": ["urgent"],
        "importance": "high",
        "messageActionFlag": "fyi",
        "withinSizeRange": {"minimumSize": 10, "maximumSize": 2000},
        "hasAttachments": False,
    },
    "exceptions": {"sensitivity": "private"},
    "actions": {
        "moveToFolder": "F-1",
        "assignCategories": ["Red"],
        "stopProcessingRules": True,
        "markAsRead": False,
    },
}


@pytest.fixture
def transport():
    return MockTransport()


@pytest.fixture
def account(transport):
    return make_account(transport)


def test_rules_reads_every_rule(account, transport):
    transport.add({"value": [GRAPH_RULE]})
    (rule,) = account.rules
    assert transport.requests[0].method == "GET" and transport.requests[0].path == RULES
    assert rule.account is account
    assert (rule.id, rule.display_name, rule.priority) == ("AQAAAJ5dZqA=", "From boss", 2)
    assert rule.is_enabled is True
    assert (rule.is_in_error, rule.is_not_supported) == (None, None)  # EWS: left out when false
    conditions = rule.conditions
    assert conditions.from_addresses == [Address(name="Boss", email_address="boss@example.com")]
    assert conditions.contains_subject_strings == ["urgent"]
    assert (conditions.importance, conditions.flagged_for_action) == ("High", "FYI")
    assert conditions.within_size_range == WithinSizeRange(minimum_size=10, maximum_size=2000)
    assert conditions.has_attachments is None  # Graph lists every false flag; exchangelib reads None
    assert rule.exceptions == Exceptions(sensitivity="Private")
    assert rule.actions.move_to_folder == MoveToFolder(folder_id=FolderId("F/1"))  # EWS's id form
    assert rule.actions.assign_categories == ["Red"]
    assert rule.actions.stop_processing_rules is True and rule.actions.mark_as_read is None


def test_create_rule_posts_graphs_names_and_sets_the_id(account, transport):
    transport.add({"id": "NEW="})
    rule = Rule(
        account=account,
        display_name="Move reports",
        priority=1,
        is_enabled=True,
        conditions=Conditions(
            contains_subject_strings=["report"],
            from_addresses=["a@example.com"],
            flagged_for_action="FollowUp",
        ),
        exceptions=Exceptions(is_automatic_reply=True),
        actions=Actions(
            move_to_folder=Folder(account, "AB/c+d"), mark_importance="Low", stop_processing_rules=True
        ),
    )
    rule.save()
    request = transport.requests[0]
    assert (request.method, request.path) == ("POST", RULES)
    assert request.json == {
        "displayName": "Move reports",
        "sequence": 1,
        "isEnabled": True,
        "conditions": {
            "subjectContains": ["report"],
            "fromAddresses": [{"emailAddress": {"address": "a@example.com"}}],
            "messageActionFlag": "followUp",
        },
        "exceptions": {"isAutomaticReply": True},
        "actions": {"moveToFolder": "AB-c_d", "markImportance": "low", "stopProcessingRules": True},
    }
    assert rule.id == "NEW="


def test_a_well_known_folder_is_sent_as_its_id(account, transport):
    transport.add({"id": "JUNK-ID"}).add({"id": "R="})
    account.create_rule(Rule(display_name="x", priority=1, actions=Actions(copy_to_folder=account.junk)))
    assert transport.requests[0].path == f"/users/{MAILBOX}/mailFolders/junkemail"
    assert transport.requests[1].json["actions"] == {"copyToFolder": "JUNK-ID"}


def test_set_rule_patches_and_delete_rule_clears_the_id(account, transport):
    transport.add({}).add(status=204)
    rule = Rule(account=account, id="R=", display_name="x", priority=3, actions=Actions(delete=True))
    rule.save()
    assert (transport.requests[0].method, transport.requests[0].path) == ("PATCH", f"{RULES}/R%3D")
    rule.delete()
    assert (transport.requests[1].method, transport.requests[1].path) == ("DELETE", f"{RULES}/R%3D")
    assert rule.id is None


@pytest.mark.parametrize(
    "rule, error",
    [
        (Rule(priority=1, actions=Actions(delete=True)), ValueError),  # no display_name
        (Rule(display_name="x", actions=Actions(delete=True)), ValueError),  # no priority
        (Rule(display_name="x", priority=1), ValueError),  # no actions
        (Rule(display_name="x", priority=1, actions=Actions()), ValueError),  # no action set
        (
            Rule(
                display_name="x",
                priority=1,
                actions=Actions(delete=True),
                conditions=Conditions(item_classes=["IPM.Note"]),
            ),
            errors.UnsupportedFeature,
        ),
        (
            Rule(display_name="x", priority=1, actions=Actions(send_sms_alert_to_recipients=["a@b.c"])),
            errors.UnsupportedFeature,
        ),
        (Rule(display_name="x", priority=1, actions=Actions(mark_importance="Urgent")), ValueError),
    ],
)
def test_bad_rules_fail_before_any_request(account, transport, rule, error):
    with pytest.raises(error):
        account.create_rule(rule)
    assert transport.requests == []


def test_set_and_delete_need_an_id(account, transport):
    with pytest.raises(ValueError, match="ID"):
        account.set_rule(Rule(display_name="x", priority=1, actions=Actions(delete=True)))
    with pytest.raises(ValueError, match="ID"):
        account.delete_rule(Rule(display_name="x"))
    assert transport.requests == []


def test_unknown_field_is_a_type_error():
    with pytest.raises(TypeError):
        Conditions(contains_everything=["x"])


def test_403_names_the_permission(account, transport):
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(errors.MissingPermission) as info:
        account.create_rule(Rule(display_name="x", priority=1, actions=Actions(delete=True)))
    assert info.value.required == ("MailboxSettings.ReadWrite",)


def test_rules_equal_by_value():
    one = Rule(display_name="x", priority=1, actions=Actions(assign_categories=["A"]))
    two = Rule(display_name="x", priority=1, actions=Actions(assign_categories=["A"]))
    assert one == two and hash(one) == hash(two)
    assert repr(one).startswith("Rule(id=None, display_name='x', priority=1")
