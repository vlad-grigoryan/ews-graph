"""Run one read-only scenario through exchangelib (EWS) and through ewsgraph (Graph), then diff them.

PLAN.md, "План тестов" item 5: the same script on the same mailbox, compared by internetMessageId,
times in UTC to the second. This tool is the evidence behind "drop-in": every [DIFF] it prints is a
place where an exchangelib program would see something else after switching the import.

ONLY UNTIL EWS IS SWITCHED OFF. Microsoft retires EWS in Exchange Online; a tenant that keeps it on
(PLAN.md, "Тестовый тенант": EWSEnabled=True and our client_id in EWSAllowedAppIDs, set up by
tools/tenant) can use it until 1 April 2027. After that date the exchangelib side fails and there
is nothing left to compare with. Record the results before then.

How the owner runs it (from the project root, after tools/tenant set up the tenant and .env.live):

    .venv/bin/pip install -e '.[live]'          # only if exchangelib 5.6 is missing from .venv
    # .env.live needs EWSGRAPH_LIVE=1, the app/tenant/mailbox values and EWSGRAPH_EWS_ENABLED=1
    .venv/bin/python tools/compare_ews/compare.py
    .venv/bin/python tools/compare_ews/compare.py --sender someone@contoso.com   # sender filter steps
    .venv/bin/python tools/compare_ews/compare.py --steps inbox_count,inbox_latest_50
    .venv/bin/python tools/compare_ews/compare.py --list-steps
    .venv/bin/pytest -m live tests/tools_compare            # the same run as a live test

Exit codes: 0 every step is the same, 1 differences (the report lists them), 2 could not run
(no live config, EWSGRAPH_EWS_ENABLED not 1, exchangelib missing, unknown step, accounts not built).

What the two sides need:
- ewsgraph: the app's Microsoft Graph application permissions (Mail.Read at least), token scope
  https://graph.microsoft.com/.default; built with ewsgraph.testing.live.live_account().
- exchangelib: the "Office 365 Exchange Online" application permission full_access_as_app (or
  EWS.AccessAsApp via RBAC for Applications), token scope https://outlook.office365.com/.default.
  App-only EWS must name the mailbox in every request, so the Account uses access_type=IMPERSONATION
  and the credentials carry an Identity (exchangelib then sends ExchangeImpersonation and
  X-AnchorMailbox; the ApplicationImpersonation RBAC role is not needed for this). The server version
  is given (Exchange Online), so exchangelib does not probe for it. exchangelib 5.6 signs in with a
  client secret only; with a certificate this tool gets the EWS token itself through MSAL and hands
  it to exchangelib, which then cannot renew it (a token lasts about an hour: plenty for one run).

Read-only: the steps (scenarios.py) only read folders, query, slice, count and list child folders.
The mailbox is live, so mail that arrives or is read during the run shows up as a difference: run it
when the mailbox is quiet, and run it again before trusting a difference.

Secrets: nothing here prints the client secret, the private key or a token; error texts have URL
query strings redacted (ewsgraph._redaction). The report does print subjects and addresses of the
test mailbox's messages.
"""

from __future__ import annotations

import argparse
import datetime as dt
import sys
import time
from collections.abc import Callable, Iterable, Mapping
from pathlib import Path
from typing import Any, TextIO

if __package__ in (None, ""):  # run as a script: make `tools.compare_ews` importable
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from tools.compare_ews.diffing import SideResult, StepOutcome, compare_step, format_report  # noqa: E402
from tools.compare_ews.normalize import (  # noqa: E402
    describe_error,
    normalise_folders,
    normalise_items,
    plain,
)
from tools.compare_ews.scenarios import DEFAULT_SCENARIO, Step, select_steps, validate_scenario  # noqa: E402

EWS_SHUTDOWN = dt.date(2027, 4, 1)
EWS_SERVER = "outlook.office365.com"
EWS_SCOPE = "https://outlook.office365.com/.default"

EXIT_SAME, EXIT_DIFFERENT, EXIT_CANNOT_RUN = 0, 1, 2


class SetupError(Exception):
    """The comparison cannot start (missing package, refused token, bad configuration)."""


# --- running a scenario --------------------------------------------------------------------------


def _side_value(account: Any, value: Any) -> Any:
    """exchangelib wants its own EWSDateTime (in its own UTC zone) in queries; ewsgraph takes any aware
    datetime. The run parameters are plain aware datetimes."""
    if isinstance(value, dt.datetime) and type(account).__module__.split(".")[0] == "exchangelib":
        from exchangelib import UTC, EWSDateTime

        utc = value.astimezone(dt.timezone.utc)
        return EWSDateTime(utc.year, utc.month, utc.day, utc.hour, utc.minute, utc.second, tzinfo=UTC)
    return value


def build_queryset(account: Any, step: Step, params: Mapping[str, Any]) -> Any:
    """The exchangelib-style QuerySet of an "items" or "count" step. The same calls on both sides."""
    folder = getattr(account, step.folder)
    if step.view:
        start, end = (_side_value(account, params[name]) for name in ("calendar_start", "calendar_end"))
        qs = folder.view(start=start, end=end)
    else:
        qs = folder.all()
    if step.search is not None:
        qs = qs.filter(step.search)
    filters = {key: _side_value(account, value) for key, value in step.resolved_filters(params).items()}
    if filters:
        qs = qs.filter(**filters)
    excluded = step.resolved_filters(params, exclude=True)
    exclude = {key: _side_value(account, value) for key, value in excluded.items()}
    if exclude:
        qs = qs.exclude(**exclude)
    if step.order_by:
        qs = qs.order_by(*step.order_by)
    if step.query_only is not None:
        qs = qs.only(*step.query_only)
    return qs


def free_busy_value(account: Any, params: Mapping[str, Any]) -> dict[str, dict[str, Any]]:
    """get_free_busy_info() for the mailbox and an address without a mailbox, from today 00:00 UTC."""
    from tools.compare_ews.normalize import free_busy_record
    from tools.compare_ews.scenarios import FREE_BUSY_DAYS

    mailbox = params["mailbox"]
    nobody = "ewsgraph-compare-nobody@" + mailbox.split("@", 1)[1]
    today = dt.datetime.now(dt.timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
    start = _side_value(account, today)
    end = _side_value(account, today + dt.timedelta(days=FREE_BUSY_DAYS))
    who = [(account, "Required", False), (nobody, "Required", False)]
    views = list(account.protocol.get_free_busy_info(who, start, end, merged_free_busy_interval=60))
    return {address: free_busy_record(view) for address, view in zip((mailbox, nobody), views, strict=True)}


def _recipient(entry: Any) -> str:
    if isinstance(entry, BaseException):
        return type(entry).__name__
    mailbox = entry[0] if isinstance(entry, tuple) else entry
    return f"{mailbox.name} <{str(mailbox.email_address).lower()}> {mailbox.mailbox_type}"


def directory_value(account: Any) -> dict[str, dict[str, Any]]:
    from tools.compare_ews.scenarios import DIRECTORY_LISTS, DIRECTORY_NAMES

    mailbox = account.primary_smtp_address
    values = {"mailbox": mailbox, "domain": mailbox.split("@", 1)[1]}
    records: dict[str, dict[str, Any]] = {}
    for name in DIRECTORY_NAMES:
        name = name.format(**values)
        try:
            found = [_recipient(entry) for entry in account.protocol.resolve_names([name])]
        except Exception as exc:  # noqa: BLE001 - compared as the error's class
            found = [type(exc).__name__]
        records[f"resolve_names {name}"] = {"results": found}
    for address in DIRECTORY_LISTS:
        address = address.format(**values)
        try:
            members = sorted(_recipient(m) for m in account.protocol.expand_dl(address))
        except Exception as exc:  # noqa: BLE001
            members = [type(exc).__name__]
        records[f"expand_dl {address}"] = {"results": members}
    return records


def run_side(account: Any, step: Step, params: Mapping[str, Any]) -> SideResult:
    """Run one step on one account. Any exception becomes the step's error on this side."""
    try:
        if step.kind == "freebusy":
            return SideResult(value=free_busy_value(account, params))
        if step.kind == "rooms":
            records = {}
            for roomlist in account.protocol.get_roomlists():
                rooms = sorted(
                    f"{r.name} <{str(r.email_address).lower()}>"
                    for r in account.protocol.get_rooms(roomlist.email_address)
                )
                records[str(roomlist.email_address).lower()] = {
                    "name": roomlist.name,
                    "kind": type(roomlist).__name__,
                    "rooms": rooms,
                }
            return SideResult(value=records)
        if step.kind == "directory":
            return SideResult(value=directory_value(account))
        if step.kind == "rules":
            return SideResult(
                value={
                    str(rule.display_name): {name: plain(getattr(rule, name)) for name in step.fields}
                    for rule in account.rules
                }
            )
        if step.kind == "oof":
            oof = account.oof_settings
            return SideResult(value={"oof": {name: plain(getattr(oof, name)) for name in step.fields}})
        if step.kind == "count":
            return SideResult(value=build_queryset(account, step, params).count())
        if step.kind == "items":
            qs = build_queryset(account, step, params)
            # exchangelib's slice is an iterator, ewsgraph's a QuerySet: both iterate the same way
            items = qs[: step.limit] if step.limit is not None else qs
            return SideResult(value=normalise_items(items, step.fields, key=step.key))
        folder = getattr(account, step.folder)
        for name in step.path:
            folder = folder / name
        if step.kind == "tree":
            return SideResult(value=folder.tree())
        if step.listing == "walk":
            folders = folder.walk()
        elif step.listing == "glob":
            folders = folder.glob(step.pattern)
        else:
            folders = folder.children
        return SideResult(value=normalise_folders(folders, step.fields, key=step.folder_key))
    except Exception as exc:  # the report shows it; the other steps still run
        return SideResult(error=describe_error(exc))


def run_scenario(
    steps: Iterable[Step], exchangelib_account: Any, ewsgraph_account: Any, params: Mapping[str, Any]
) -> list[StepOutcome]:
    """Each step on exchangelib, then at once on ewsgraph (to keep the gap short), then compared."""
    outcomes = []
    for step in validate_scenario(steps):
        left = run_side(exchangelib_account, step, params)
        right = run_side(ewsgraph_account, step, params)
        outcomes.append(compare_step(step, left, right))
    return outcomes


# --- the two accounts ----------------------------------------------------------------------------


def ews_token_from_certificate(config: Any, *, now: Callable[[], float] = time.time) -> dict[str, Any]:
    """An app-only EWS token (OAuth2Token-shaped dict) signed with the app's certificate, via MSAL."""
    import msal

    from ewsgraph.testing.live import live_credentials

    credential = live_credentials(config).certificate  # the checked MSAL client_credential dict
    app = msal.ConfidentialClientApplication(
        config.client_id,
        client_credential=credential,
        authority=f"https://login.microsoftonline.com/{config.tenant_id}",
    )
    result = app.acquire_token_for_client(scopes=[EWS_SCOPE])
    if not isinstance(result, Mapping) or not result.get("access_token"):
        result = result if isinstance(result, Mapping) else {}
        description = " ".join(str(result.get("error_description", "")).split())[:300]
        raise SetupError(f"Entra ID refused an EWS token: {result.get('error', 'no token')}: {description}")
    expires_in = int(result.get("expires_in") or 3600)
    return {
        "access_token": result["access_token"],
        "token_type": result.get("token_type") or "Bearer",
        "expires_in": expires_in,
        "expires_at": now() + expires_in,
    }


def build_exchangelib_account(config: Any, mailbox: str) -> Any:
    """exchangelib Account for app-only EWS on Exchange Online. No request is sent here."""
    try:
        from exchangelib import IMPERSONATION, UTC, Account, Configuration, Identity, OAuth2Credentials
        from exchangelib.version import EXCHANGE_O365, Version
    except ImportError as exc:
        raise SetupError(
            "exchangelib is not installed in this environment: .venv/bin/pip install -e '.[live]'"
        ) from exc
    identity = Identity(primary_smtp_address=mailbox)
    if config.client_secret:
        credentials = OAuth2Credentials(
            client_id=config.client_id,
            client_secret=config.client_secret,
            tenant_id=config.tenant_id,
            identity=identity,
        )
    else:
        credentials = OAuth2Credentials(
            client_id=config.client_id,
            client_secret=None,
            tenant_id=config.tenant_id,
            identity=identity,
            access_token=ews_token_from_certificate(config),
        )
    configuration = Configuration(
        server=EWS_SERVER, credentials=credentials, version=Version(build=EXCHANGE_O365)
    )
    return Account(
        primary_smtp_address=mailbox,
        config=configuration,
        autodiscover=False,
        access_type=IMPERSONATION,
        default_timezone=UTC,
    )


def build_ewsgraph_account(config: Any, mailbox: str) -> Any:
    from ewsgraph.testing.live import live_account

    return live_account(config, mailbox)


def build_accounts(config: Any, mailbox: str) -> tuple[Any, Any]:
    return build_exchangelib_account(config, mailbox), build_ewsgraph_account(config, mailbox)


# --- command line --------------------------------------------------------------------------------


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="compare.py",
        description="Read-only comparison of exchangelib (EWS) and ewsgraph (Graph) on one mailbox. "
        "Works only while EWS is on for the tenant (until 1 April 2027).",
    )
    parser.add_argument("--env-file", type=Path, help="live settings file (default: the project's .env.live)")
    parser.add_argument("--mailbox", help="mailbox to compare (default: EWSGRAPH_MAILBOX)")
    parser.add_argument("--sender", help="address for the sender filter steps (default: the mailbox)")
    parser.add_argument(
        "--calendar-from",
        type=dt.date.fromisoformat,
        help="calendar window start, YYYY-MM-DD (default: today - 30)",
    )
    parser.add_argument(
        "--calendar-to",
        type=dt.date.fromisoformat,
        help="calendar window end, YYYY-MM-DD (default: today + 120)",
    )
    parser.add_argument("--steps", help="comma-separated step names to run (default: all)")
    parser.add_argument("--list-steps", action="store_true", help="print the steps and exit")
    return parser


def main(
    argv: list[str] | None = None,
    *,
    account_factory: Callable[[Any, str], tuple[Any, Any]] | None = None,
    scenario: Iterable[Step] = DEFAULT_SCENARIO,
    today: dt.date | None = None,
    out: TextIO | None = None,
    err: TextIO | None = None,
) -> int:
    out = out or sys.stdout
    err = err or sys.stderr
    try:
        args = _parser().parse_args(argv)
    except SystemExit as exc:  # argparse: --help is 0, a usage error 2
        return int(exc.code or 0)
    steps = validate_scenario(scenario)
    if args.list_steps:
        for step in steps:
            print(f"{step.name:32} {step.kind:8} {step.description}", file=out)
        return EXIT_SAME
    if args.steps:
        try:
            steps = select_steps(steps, args.steps.split(","))
        except KeyError as exc:
            print(f"compare: {exc.args[0]}; --list-steps shows the names", file=err)
            return EXIT_CANNOT_RUN
        if not steps:
            print("compare: --steps names no step", file=err)
            return EXIT_CANNOT_RUN

    from ewsgraph.testing.live import load_live_config

    config = load_live_config(args.env_file)
    if config is None:
        print(
            "compare: no live configuration. Set EWSGRAPH_LIVE=1, EWSGRAPH_TENANT_ID, EWSGRAPH_CLIENT_ID, "
            "EWSGRAPH_CLIENT_SECRET (or EWSGRAPH_CERTIFICATE_PATH) and EWSGRAPH_MAILBOX in the environment "
            "or .env.live (see src/ewsgraph/testing/live.py).",
            file=err,
        )
        return EXIT_CANNOT_RUN
    if not config.ews_enabled:
        print(
            "compare: EWSGRAPH_EWS_ENABLED is not 1. Set it once EWS is on for the tenant and the app "
            "(EWSEnabled, EWSAllowedAppIDs, full_access_as_app with admin consent).",
            file=err,
        )
        return EXIT_CANNOT_RUN
    if (today or dt.date.today()) >= EWS_SHUTDOWN:
        print(
            f"compare: warning: EWS in Exchange Online was due to be switched off on {EWS_SHUTDOWN}; "
            "the exchangelib side will most likely fail.",
            file=err,
        )
    mailbox = args.mailbox or config.mailbox
    day = today or dt.date.today()
    window = (
        args.calendar_from or day - dt.timedelta(days=30),
        args.calendar_to or day + dt.timedelta(days=120),
    )
    if window[1] <= window[0]:
        print("compare: --calendar-to must be after --calendar-from", file=err)
        return EXIT_CANNOT_RUN
    start, end = (dt.datetime(d.year, d.month, d.day, tzinfo=dt.timezone.utc) for d in window)
    params = {
        "mailbox": mailbox,
        "sender": args.sender or mailbox,
        "calendar_start": start,
        "calendar_end": end,
    }
    try:
        exchangelib_account, ewsgraph_account = (account_factory or build_accounts)(config, mailbox)
    except Exception as exc:
        print(f"compare: could not set up the accounts: {describe_error(exc)}", file=err)
        return EXIT_CANNOT_RUN
    outcomes = run_scenario(steps, exchangelib_account, ewsgraph_account, params)
    shown = {"sender": params["sender"], "calendar": f"{window[0]}..{window[1]}"}
    print(format_report(outcomes, mailbox=mailbox, params=shown), file=out)
    return EXIT_SAME if all(o.same for o in outcomes) else EXIT_DIFFERENT


if __name__ == "__main__":
    sys.exit(main())
