"""exchangelib's inbox rules on Graph's messageRules.

``account.rules`` (GET /users/{id}/mailFolders/inbox/messageRules), ``account.create_rule(rule)``
(POST), ``account.set_rule(rule)`` (PATCH) and ``account.delete_rule(rule)`` (DELETE), with exchangelib's
classes: Rule, Conditions, Exceptions, Actions, CopyToFolder, MoveToFolder, WithinSizeRange and
WithinDateRange (exchangelib.properties). Permission: MailboxSettings.ReadWrite (Read for reading).

Graph's names differ: Rule.priority is Graph's ``sequence``, is_in_error ``hasError``,
is_not_supported ``isReadOnly``; condition and action names map one to one (``_CONDITIONS``,
``_ACTIONS``). What Graph has no field for (conditions from_connected_accounts, item_classes,
message_classifications, within_date_range; actions send_sms_alert_to_recipients and
server_reply_with_message) raises UnsupportedFeature before any request, never a rule that silently
does less.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from . import _ids, errors
from .contracts import GraphRequest
from .fields import Mailbox

__all__ = [
    "Actions",
    "Address",
    "Conditions",
    "CopyToFolder",
    "Exceptions",
    "MoveToFolder",
    "Rule",
    "WithinDateRange",
    "WithinSizeRange",
]

PERMISSION = "MailboxSettings.ReadWrite"
_NOT_IN_GRAPH = "Graph's message rules have no field for it"

IMPORTANCES = ("Low", "Normal", "High")
SENSITIVITIES = ("Normal", "Personal", "Private", "Confidential")
FLAG_ACTIONS = (
    "Any",
    "Call",
    "DoNotForward",
    "FollowUp",
    "FYI",
    "Forward",
    "NoResponseNecessary",
    "Read",
    "Reply",
    "ReplyToAll",
    "Review",
)
_FLAG_TO_GRAPH = {name: "fyi" if name == "FYI" else name[0].lower() + name[1:] for name in FLAG_ACTIONS}
_FLAG_FROM_GRAPH = {value.lower(): name for name, value in _FLAG_TO_GRAPH.items()}


@dataclass
class Address(Mailbox):
    """exchangelib.properties.Address: a Mailbox as rules read it (from_addresses, forward_to...)."""


class _Element:
    """exchangelib's EWSElement for rules: keyword fields, equality by value, exchangelib's repr."""

    FIELDS: tuple[str, ...] = ()
    LISTS: frozenset[str] = frozenset()

    def __init__(self, **kwargs: Any):
        for name in self.FIELDS:
            setattr(self, name, None)
        for name, value in kwargs.items():
            if name not in self.FIELDS:
                raise TypeError(f"{type(self).__name__} has no field {name!r}")
            setattr(self, name, value)

    def _values(self) -> tuple:
        return tuple(
            tuple(getattr(self, name) or ()) if name in self.LISTS else getattr(self, name)
            for name in self.FIELDS
        )

    def __eq__(self, other: object) -> bool:
        return type(other) is type(self) and other._values() == self._values()

    def __hash__(self) -> int:
        return hash(tuple(repr(value) for value in self._values()))

    def __repr__(self) -> str:
        args = ", ".join(f"{name}={getattr(self, name)!r}" for name in self.FIELDS)
        return f"{type(self).__name__}({args})"


class WithinDateRange(_Element):
    FIELDS = ("start_date_time", "end_date_time")


class WithinSizeRange(_Element):
    """Sizes in kilobytes, as Graph and EWS keep them."""

    FIELDS = ("minimum_size", "maximum_size")


# exchangelib condition -> (Graph predicate, kind); kind None: Graph has no such predicate
_CONDITIONS: dict[str, tuple[str | None, str]] = {
    "categories": ("categories", "strings"),
    "contains_body_strings": ("bodyContains", "strings"),
    "contains_header_strings": ("headerContains", "strings"),
    "contains_recipient_strings": ("recipientContains", "strings"),
    "contains_sender_strings": ("senderContains", "strings"),
    "contains_subject_or_body_strings": ("bodyOrSubjectContains", "strings"),
    "contains_subject_strings": ("subjectContains", "strings"),
    "flagged_for_action": ("messageActionFlag", "flag"),
    "from_addresses": ("fromAddresses", "addresses"),
    "from_connected_accounts": (None, "strings"),
    "has_attachments": ("hasAttachments", "bool"),
    "importance": ("importance", "importance"),
    "is_approval_request": ("isApprovalRequest", "bool"),
    "is_automatic_forward": ("isAutomaticForward", "bool"),
    "is_automatic_reply": ("isAutomaticReply", "bool"),
    "is_encrypted": ("isEncrypted", "bool"),
    "is_meeting_request": ("isMeetingRequest", "bool"),
    "is_meeting_response": ("isMeetingResponse", "bool"),
    "is_ndr": ("isNonDeliveryReport", "bool"),
    "is_permission_controlled": ("isPermissionControlled", "bool"),
    "is_read_receipt": ("isReadReceipt", "bool"),
    "is_signed": ("isSigned", "bool"),
    "is_voicemail": ("isVoicemail", "bool"),
    "item_classes": (None, "strings"),
    "message_classifications": (None, "strings"),
    "not_sent_to_me": ("notSentToMe", "bool"),
    "sent_cc_me": ("sentCcMe", "bool"),
    "sent_only_to_me": ("sentOnlyToMe", "bool"),
    "sent_to_addresses": ("sentToAddresses", "addresses"),
    "sent_to_me": ("sentToMe", "bool"),
    "sent_to_or_cc_me": ("sentToOrCcMe", "bool"),
    "sensitivity": ("sensitivity", "sensitivity"),
    "within_date_range": (None, "date_range"),
    "within_size_range": ("withinSizeRange", "size_range"),
}

_ACTIONS: dict[str, tuple[str | None, str]] = {
    "assign_categories": ("assignCategories", "strings"),
    "copy_to_folder": ("copyToFolder", "folder"),
    "delete": ("delete", "bool"),
    "forward_as_attachment_to_recipients": ("forwardAsAttachmentTo", "addresses"),
    "forward_to_recipients": ("forwardTo", "addresses"),
    "mark_importance": ("markImportance", "importance"),
    "mark_as_read": ("markAsRead", "bool"),
    "move_to_folder": ("moveToFolder", "folder"),
    "permanent_delete": ("permanentDelete", "bool"),
    "redirect_to_recipients": ("redirectTo", "addresses"),
    "send_sms_alert_to_recipients": (None, "addresses"),
    "server_reply_with_message": (None, "item_id"),
    "stop_processing_rules": ("stopProcessingRules", "bool"),
}


class Conditions(_Element):
    """What a message must match (exchangelib.properties.Conditions)."""

    FIELDS = tuple(_CONDITIONS)
    LISTS = frozenset(name for name, (_, kind) in _CONDITIONS.items() if kind in ("strings", "addresses"))


class Exceptions(Conditions):
    """What exempts a message from the rule (exchangelib.properties.Exceptions)."""


class CopyToFolder(_Element):
    """The folder of a copy action: ``folder_id`` (FolderId) or ``distinguished_folder_id``."""

    FIELDS = ("folder_id", "distinguished_folder_id")


class MoveToFolder(CopyToFolder):
    pass


class Actions(_Element):
    """What the rule does (exchangelib.properties.Actions)."""

    FIELDS = tuple(_ACTIONS)
    LISTS = frozenset(name for name, (_, kind) in _ACTIONS.items() if kind in ("strings", "addresses"))


class Rule(_Element):
    """An inbox rule (exchangelib.properties.Rule). ``Rule(account=..., display_name=..., priority=...,
    actions=Actions(...))``; ``save()`` creates or updates it, ``delete()`` removes it."""

    FIELDS = (
        "id",
        "display_name",
        "priority",
        "is_enabled",
        "is_not_supported",
        "is_in_error",
        "conditions",
        "exceptions",
        "actions",
    )

    def __init__(self, **kwargs: Any):
        self.account = kwargs.pop("account", None)
        super().__init__(**kwargs)

    def __hash__(self) -> int:
        return super().__hash__()

    def clean(self, version: Any = None) -> None:
        """exchangelib's checks: display_name, priority and actions are required."""
        if not self.display_name:
            raise ValueError("'display_name' is required")
        if self.priority is None:
            raise ValueError("'priority' is required")
        if not isinstance(self.priority, int) or isinstance(self.priority, bool) or self.priority < 1:
            raise ValueError(f"'priority' must be a positive integer, not {self.priority!r}")
        if self.actions is None:
            raise ValueError("'actions' is required")
        if not isinstance(self.actions, Actions):
            raise TypeError(f"'actions' must be an Actions, not {type(self.actions).__name__}")
        for name, cls in (("conditions", Conditions), ("exceptions", Exceptions)):
            value = getattr(self, name)
            if value is not None and not isinstance(value, cls):
                raise TypeError(f"'{name}' must be a {cls.__name__}, not {type(value).__name__}")

    def save(self) -> Rule:
        if self.account is None:
            raise ValueError("Rule has no account: Rule(account=account, ...)")
        if self.id is None:
            self.account.create_rule(self)
        else:
            self.account.set_rule(self)
        return self

    def delete(self) -> None:
        if self.account is None:
            raise ValueError("Rule has no account: Rule(account=account, ...)")
        self.account.delete_rule(self)


# --- conversion ---------------------------------------------------------------------------------------


def _choice(name: str, value: Any, choices: tuple[str, ...]) -> str:
    if value not in choices:
        raise ValueError(f"'{name}' must be one of {choices}, not {value!r}")
    return value


def _strings(name: str, value: Any) -> list[str]:
    if isinstance(value, str) or not all(isinstance(v, str) for v in value):
        raise ValueError(f"'{name}' must be a list of strings, not {value!r}")
    return list(value)


def _recipient(name: str, value: Any) -> dict:
    if isinstance(value, str):
        value = Mailbox(email_address=value)
    address = getattr(value, "email_address", None)
    if not address:
        raise ValueError(f"'{name}' entries must be Mailbox objects or addresses, not {value!r}")
    entry = {"address": address}
    if getattr(value, "name", None):
        entry["name"] = value.name
    return {"emailAddress": entry}


def _folder_graph_id(account: Any, name: str, value: Any) -> str:
    from .folders import BaseFolder
    from .properties import DistinguishedFolderId

    if isinstance(value, CopyToFolder):
        value = value.folder_id or value.distinguished_folder_id
    if isinstance(value, BaseFolder):
        value = value.id
    if isinstance(value, DistinguishedFolderId):
        value = _well_known_id(account, value.id)
    folder_id = getattr(value, "id", value)
    if not isinstance(folder_id, str) or not folder_id:
        raise ValueError(f"'{name}' must be a folder or a FolderId with an id, not {value!r}")
    return _ids.to_graph(folder_id)


def _well_known_id(account: Any, name: str) -> str:
    """Graph's rule actions take a folder id, not a well-known name: read the id once."""
    request = GraphRequest(
        "GET",
        f"{account.mailbox_path}/mailFolders/{name}",
        params={"$select": "id"},
        mailbox=account.primary_smtp_address,
    )
    return _send(account, request, "Mail.ReadWrite")["id"]


def _to_graph(account: Any, element: _Element | None, table: dict, cls_name: str) -> dict:
    result: dict[str, Any] = {}
    if element is None:
        return result
    for name, (graph, kind) in table.items():
        value = getattr(element, name)
        if value is None or (name in element.LISTS and not value) or value is False and kind == "bool":
            continue
        if graph is None:
            raise errors.UnsupportedFeature(
                f"{cls_name}.{name} is not supported by ewsgraph: {_NOT_IN_GRAPH}.", reason=_NOT_IN_GRAPH
            )
        if kind == "strings":
            result[graph] = _strings(name, value)
        elif kind == "addresses":
            result[graph] = [_recipient(name, v) for v in value]
        elif kind == "bool":
            if not isinstance(value, bool):
                raise ValueError(f"'{name}' must be a bool, not {value!r}")
            result[graph] = value
        elif kind == "importance":
            result[graph] = _choice(name, value, IMPORTANCES).lower()
        elif kind == "sensitivity":
            result[graph] = _choice(name, value, SENSITIVITIES).lower()
        elif kind == "flag":
            result[graph] = _FLAG_TO_GRAPH[_choice(name, value, FLAG_ACTIONS)]
        elif kind == "size_range":
            if not isinstance(value, WithinSizeRange):
                raise TypeError(f"'{name}' must be a WithinSizeRange, not {type(value).__name__}")
            result[graph] = {"minimumSize": value.minimum_size, "maximumSize": value.maximum_size}
        elif kind == "folder":
            result[graph] = _folder_graph_id(account, name, value)
    return result


def _mailbox(recipient: dict) -> Address:
    address = recipient.get("emailAddress") or {}
    return Address(name=address.get("name"), email_address=address.get("address"))


def _from_graph(data: dict | None, table: dict, cls: type) -> Any:
    from .properties import FolderId

    if not data:
        return None
    values: dict[str, Any] = {}
    for name, (graph, kind) in table.items():
        if graph is None or data.get(graph) is None:
            continue
        value = data[graph]
        if kind == "strings":
            value = list(value) or None
        elif kind == "addresses":
            value = [_mailbox(r) for r in value] or None
        elif kind == "importance":
            value = value.capitalize()
        elif kind == "sensitivity":
            value = value.capitalize()
        elif kind == "flag":
            value = _FLAG_FROM_GRAPH.get(str(value).lower(), value)
        elif kind == "size_range":
            value = WithinSizeRange(
                minimum_size=value.get("minimumSize"), maximum_size=value.get("maximumSize")
            )
        elif kind == "folder":
            folder_cls = MoveToFolder if graph == "moveToFolder" else CopyToFolder
            value = folder_cls(folder_id=FolderId(_ids.to_ews(value)))
        elif kind == "bool" and value is False:
            continue  # Graph lists every false flag; exchangelib reads an unset one as None
        if value is not None:
            values[name] = value
    return cls(**values) if values else None


def rule_to_graph(account: Any, rule: Rule) -> dict:
    rule.clean()
    body: dict[str, Any] = {
        "displayName": rule.display_name,
        "sequence": rule.priority,
        "isEnabled": True if rule.is_enabled is None else bool(rule.is_enabled),
    }
    body["conditions"] = _to_graph(account, rule.conditions, _CONDITIONS, "Conditions")
    body["exceptions"] = _to_graph(account, rule.exceptions, _CONDITIONS, "Exceptions")
    body["actions"] = _to_graph(account, rule.actions, _ACTIONS, "Actions")
    if not body["actions"]:
        raise ValueError("'actions' must set at least one action")
    return body


def rule_from_graph(account: Any, data: dict) -> Rule:
    return Rule(
        account=account,
        id=data.get("id"),
        display_name=data.get("displayName"),
        priority=data.get("sequence"),
        is_enabled=data.get("isEnabled"),
        is_not_supported=data.get("isReadOnly") or None,  # EWS leaves both out when false: None
        is_in_error=data.get("hasError") or None,
        conditions=_from_graph(data.get("conditions"), _CONDITIONS, Conditions),
        exceptions=_from_graph(data.get("exceptions"), _CONDITIONS, Exceptions),
        actions=_from_graph(data.get("actions"), _ACTIONS, Actions),
    )


# --- requests -------------------------------------------------------------------------------------------


def _path(account: Any, rule_id: str | None = None) -> str:
    from urllib.parse import quote

    path = f"{account.mailbox_path}/mailFolders/inbox/messageRules"
    return f"{path}/{quote(rule_id, safe='')}" if rule_id else path


def _send(account: Any, request: GraphRequest, permission: str = PERMISSION) -> Any:
    try:
        return account.transport.send(request).json
    except errors.ErrorAccessDenied as exc:
        from .items._permissions import missing_permission

        raise missing_permission(exc, permission, account) from exc


def get_rules(account: Any) -> list[Rule]:
    request = GraphRequest("GET", _path(account), mailbox=account.primary_smtp_address)
    try:
        rows = list(account.transport.paginate(request))
    except errors.ErrorAccessDenied as exc:
        from .items._permissions import missing_permission

        raise missing_permission(exc, "MailboxSettings.Read", account) from exc
    return [rule_from_graph(account, row) for row in rows]


def create_rule(account: Any, rule: Rule) -> None:
    if not isinstance(rule, Rule):
        raise TypeError(f"'rule' must be a Rule, not {type(rule).__name__}")
    body = rule_to_graph(account, rule)
    data = _send(
        account, GraphRequest("POST", _path(account), json=body, mailbox=account.primary_smtp_address)
    )
    rule.id = (data or {}).get("id")
    if not rule.id:
        raise errors.ResponseMessageError(f"Failed to create rule ({rule.display_name})!")
    if rule.account is None:
        rule.account = account


def set_rule(account: Any, rule: Rule) -> None:
    if not isinstance(rule, Rule):
        raise TypeError(f"'rule' must be a Rule, not {type(rule).__name__}")
    if not rule.id:
        raise ValueError("Rule must have an ID")
    body = rule_to_graph(account, rule)
    _send(
        account,
        GraphRequest("PATCH", _path(account, rule.id), json=body, mailbox=account.primary_smtp_address),
    )


def delete_rule(account: Any, rule: Rule) -> None:
    if not isinstance(rule, Rule):
        raise TypeError(f"'rule' must be a Rule, not {type(rule).__name__}")
    if not rule.id:
        raise ValueError("Rule must have an ID")
    _send(account, GraphRequest("DELETE", _path(account, rule.id), mailbox=account.primary_smtp_address))
    rule.id = None
