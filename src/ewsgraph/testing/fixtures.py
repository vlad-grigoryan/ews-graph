"""Runner for language-neutral test cases in spec/fixtures/*.json.

Schema: spec/schemas/fixture.schema.json.

The same fixture files will later drive the npm package, so nothing here is Python-specific
except how a `call` is turned into exchangelib-style calls.
"""

from __future__ import annotations

import datetime as dt
from typing import Any
from urllib.parse import unquote

from ..account import Account
from ..configuration import Configuration
from .mock import MockTransport

MAILBOX = "user@example.com"


class _NoCredentials:
    client_id = None
    tenant_id = None

    def get_token(  # pragma: no cover
        self, force_refresh: bool = False, rejected_token: str | None = None
    ) -> str:
        raise AssertionError("fixtures never authenticate")


def decode_value(value: Any) -> Any:
    """JSON -> Python value. {"$datetime": ISO-8601 with Z or offset} -> aware datetime."""
    if isinstance(value, dict) and "$datetime" in value:
        return dt.datetime.fromisoformat(value["$datetime"].replace("Z", "+00:00"))
    if isinstance(value, dict) and "$date" in value:
        return dt.date.fromisoformat(value["$date"])
    if isinstance(value, list):
        return [decode_value(v) for v in value]
    return value


def _lookup_kwarg(field: str, lookup: str, value: Any) -> dict[str, Any]:
    if lookup == "exact":
        key = field  # exchangelib's plain field=value
    elif lookup == "exact_case":
        key = f"{field}__exact"
    else:
        key = f"{field}__{lookup}"
    return {key: decode_value(value)}


def build_q(node: Any):
    """[field, lookup, value] | {"and": [...]} | {"or": [...]} | {"not": node} -> Q."""
    from ..query import Q

    if isinstance(node, list):
        return Q(**_lookup_kwarg(*node))
    if "and" in node or "or" in node:
        op = "and" if "and" in node else "or"
        parts = [build_q(child) for child in node[op]]
        result = parts[0]
        for part in parts[1:]:
            result = (result & part) if op == "and" else (result | part)
        return result
    if "not" in node:
        return ~build_q(node["not"])
    raise ValueError(f"bad where node: {node!r}")


def make_account(transport: MockTransport) -> Account:
    return Account(MAILBOX, config=Configuration(credentials=_NoCredentials(), transport=transport))


def execute_call(account: Account, call: dict[str, Any]) -> Any:
    folder = getattr(account, call.get("folder", "inbox"))
    qs = folder.all()
    if "search" in call:
        qs = qs.filter(call["search"])
    for item in call.get("filter", []):
        qs = qs.filter(**_lookup_kwarg(*item))
    if "where" in call:
        qs = qs.filter(build_q(call["where"]))
    for item in call.get("exclude", []):
        qs = qs.exclude(**_lookup_kwarg(*item))
    if "order_by" in call:
        qs = qs.order_by(*call["order_by"])
    if "only" in call:
        qs = qs.only(*call["only"])
    if "slice" in call:
        start, stop = call["slice"]
        qs = qs[start:stop]
    terminal = call.get("terminal", "list")
    if terminal == "list":
        return list(qs)
    if terminal == "count":
        return qs.count()
    if terminal == "exists":
        return qs.exists()
    if terminal == "get":
        return qs.get()
    if terminal == "values":
        return list(qs.values(*call.get("terminal_args", [])))
    if terminal == "values_list":
        return list(qs.values_list(*call.get("terminal_args", []), flat=call.get("flat", False)))
    raise ValueError(f"unknown terminal {terminal!r}")


def check_request(actual, expected: dict[str, Any]) -> None:
    path = expected["path"].replace("{mailbox}", MAILBOX)
    assert actual.method == expected["method"], (actual.method, expected["method"])
    assert unquote(actual.path) == path, (actual.path, path)
    if "query" in expected:
        ignore = set(expected.get("query_ignore", []))
        got = {k: v for k, v in actual.params.items() if k not in ignore}
        assert got == expected["query"], f"query mismatch:\n got  {got}\n want {expected['query']}"
    if "json" in expected:
        assert actual.json == expected["json"], (actual.json, expected["json"])


def run_fixture(fixture: dict[str, Any]) -> None:
    from .. import errors

    transport = MockTransport()
    for rel in fixture.get("responses", []):
        if isinstance(rel, dict):
            transport.add(rel.get("json"), status=rel.get("status", 200), headers=rel.get("headers"))
        else:
            transport.add_spec_response(rel)
    account = make_account(transport)

    if "expect_error" in fixture:
        exc_type = getattr(errors, fixture["expect_error"]["type"])
        try:
            execute_call(account, fixture["call"])
        except exc_type:
            pass
        else:
            raise AssertionError(f"expected {exc_type.__name__}")
    else:
        result = execute_call(account, fixture["call"])
        expect = fixture.get("expect_result", {})
        if "count" in expect:
            n = result if isinstance(result, int) and not isinstance(result, bool) else len(result)
            assert n == expect["count"], (n, expect["count"])
        if "value" in expect:
            assert result == decode_value(expect["value"]), (result, expect["value"])

    expected = fixture.get("expect_requests", [])
    assert len(transport.requests) == len(expected), (
        f"{len(transport.requests)} requests sent, {len(expected)} expected: "
        + ", ".join(f"{r.method} {r.path}" for r in transport.requests)
    )
    for actual, exp in zip(transport.requests, expected, strict=True):
        check_request(actual, exp)
