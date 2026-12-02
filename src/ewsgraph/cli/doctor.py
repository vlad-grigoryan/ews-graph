"""``ewsgraph doctor`` (stream DR): check the app registration, its permissions and mailbox access.

PLAN.md, "Вход и права": get a token, read its ``roles``, make a probe request to the mailbox and say
which permissions are missing. Support is by e-mail only, so every finding names its fix.

Steps:
1. Token: ``ewsgraph.auth.OAuth2Credentials`` (client secret or certificate), then
   ``ewsgraph.auth.token_claims`` for roles, tid, aud and exp.
2. Probe: ``GET /users/{mailbox}/mailFolders/inbox?$select=id,totalItemCount`` through
   ``HttpTransport`` with ``FailFast`` (a diagnosis reports a throttle instead of waiting it out).
3. Verdict on what ewsgraph v0.1 needs: Mail.ReadWrite and Mail.Send (Calendars.ReadWrite,
   Contacts.ReadWrite, MailboxSettings.ReadWrite, Place.Read.All, User.Read.All, GroupMember.Read.All
   and Tasks.ReadWrite.All optional).
   Roles in the token are the Entra ID grants only. RBAC for Applications grants in Exchange Online
   never appear in a token, and the two add up (PLAN.md, "Вход и права"). So a role absent from the
   token is never reported as "not granted": it is "not in the token; may come from RBAC for
   Applications", listed under "To check" with Test-ServicePrincipalAuthorization as the check.
   Only evidence makes it MISSING: a 403 on the probe when the token has no Mail read role means the
   app cannot read this mailbox from any source, so Mail.ReadWrite is missing for it.

Exit codes (``VERDICTS``): 0 ready (no problem, nothing to check), 1 problems found (there may be
items "To check" too), 2 usage error, 3 could not verify (no problem, but items "To check" remain).
The summary line says the same: ``Result: <verdict> (exit code N).``, on one line.
Never printed: the client secret, the certificate's key or passphrase, the token. Every output text
is redacted as a whole, before it is wrapped or split into lines: known secret values (in any
length), any PEM block, JWTs and bearer tokens, credential fields, and URL query strings.

Tests inject ``credentials_factory`` (instead of OAuth2Credentials), ``http_client`` (an
``httpx.Client`` with ``httpx.MockTransport``), ``env``, ``out`` and ``err`` into ``run``.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import os
import platform
import re
import sys
import textwrap
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any, TextIO
from urllib.parse import quote, quote_plus

from .. import errors
from .._redaction import redact_url_queries
from ..contracts import GraphRequest

ENV_SECRET = "EWSGRAPH_CLIENT_SECRET"
ENV_PASSPHRASE = "EWSGRAPH_CERTIFICATE_PASSPHRASE"

EXIT_OK = 0  # ready: no problem found and nothing left to check
EXIT_PROBLEMS = 1  # at least one problem; items "To check" may remain as well
EXIT_USAGE = 2
EXIT_UNVERIFIED = 3  # no problem found, but items "To check" remain: tokens cannot show them
# The word for each code, in the epilog and in the summary line ("Result: <verdict> (exit code N).").
VERDICTS = {
    EXIT_OK: "ready",
    EXIT_PROBLEMS: "problems found",
    EXIT_USAGE: "usage error",
    EXIT_UNVERIFIED: "could not verify",
}

GRAPH_AUDIENCES = frozenset(
    {"https://graph.microsoft.com", "https://graph.microsoft.com/", "00000003-0000-0000-c000-000000000000"}
)
PROBE_SELECT = "id,totalItemCount"
# Application roles each of which lets the probe (GET mailFolders/inbox) through.
READ_ROLES = frozenset({"Mail.ReadBasic", "Mail.ReadBasic.All", "Mail.Read", "Mail.ReadWrite"})
_WIDTH = 100

# Probe outcomes.
PROBE_OK = "ok"
PROBE_NO_READ_ACCESS = "no-read-access"  # 403 with no Mail read role in the token: evidence
PROBE_FAILED = "failed"  # anything else: says nothing about the permissions

_PEM_BLOCK = re.compile(r"-----BEGIN ([A-Z0-9 ]+)-----.+?-----END \1-----", re.DOTALL)
_KEY_LABELS = ("PRIVATE KEY", "RSA PRIVATE KEY", "ENCRYPTED PRIVATE KEY")

# --- redaction (applied to every complete text before it is wrapped) ------------------------------

MASK = "********"
# Any PEM block: a complete one (whatever its line breaks: real, escaped "\n" or spaces), or one cut
# short (e.g. a truncated error body): then its base64 lines (16+ characters each, separated by
# whitespace or an escaped newline) and the headers of a traditional encrypted key, and no prose.
_PEM_ANY = re.compile(
    r"-----BEGIN (?P<label>[A-Z0-9 ]+)-----"
    r"(?P<body>.*?-----END (?P=label)-----"
    r"|(?:(?:\s|\\[rn])*(?:[A-Za-z0-9+/=]{16,}|(?:Proc-Type|DEK-Info):[^\r\n\\]*))*)",
    re.DOTALL,
)
_JWT = re.compile(r"\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]*")
_BEARER = re.compile(r"(?i)\b(bearer\s+)[A-Za-z0-9._~+/=-]{16,}")
_CREDENTIAL_FIELD = re.compile(
    r"(?i)(\b(?:client_secret|client_assertion|passphrase|password|access_token|refresh_token)"
    r"[\"']?\s*[=:]\s*[\"']?)[^\s\"'&,;}]+"
)


def _mask_pem(match: re.Match[str]) -> str:
    if not any(ch.isalnum() for ch in match.group("body")):
        return match.group(0)  # a bare marker, e.g. in a hint that names the PEM format
    return f"<{match.group('label').lower().replace(' ', '-')}-redacted>"  # one word: never wrapped


def _secret_forms(secret: str) -> set[str]:
    """The ways a secret can show up in an error text: as is, JSON- or URL-escaped, and for a PEM key
    each base64 line and the whole base64 body (an error may re-wrap or join the lines)."""
    forms = {secret, json.dumps(secret)[1:-1], repr(secret)[1:-1], quote(secret, safe=""),
             quote_plus(secret)}
    if "-----BEGIN" in secret:
        lines = [ln.strip() for ln in secret.splitlines()
                 if ln.strip() and not ln.startswith("-----") and ":" not in ln]
        forms.update(ln for ln in lines if len(ln) >= 16)
        forms.add("".join(lines))
    return {form for form in forms if form and form.strip()}


def redact(text: str, secrets: list[str]) -> str:
    """`text` with every secret replaced. Run it on the complete text, never on wrapped pieces.

    Known values are replaced whatever their length: a short passphrase may then garble an unrelated
    word, which is the price of never printing it.
    """
    text = _PEM_ANY.sub(_mask_pem, text)
    forms: set[str] = set()
    for secret in secrets:
        if secret and secret.strip():
            forms |= _secret_forms(secret)
    for form in sorted(forms, key=len, reverse=True):  # longest first: a token may contain a secret
        text = text.replace(form, MASK)
    text = _JWT.sub(MASK, text)
    text = _BEARER.sub(lambda m: m.group(1) + MASK, text)
    text = _CREDENTIAL_FIELD.sub(lambda m: m.group(1) + MASK, text)
    return redact_url_queries(text)


@dataclass(frozen=True)
class Permission:
    name: str
    required: bool
    used_for: str
    weaker: tuple[str, ...] = ()  # roles that look related but do not suffice


V01_PERMISSIONS = (
    Permission(
        "Mail.ReadWrite", True, "read, save, update, move and delete messages; attachments",
        ("Mail.Read", "Mail.ReadBasic", "Mail.ReadBasic.All"),
    ),
    Permission("Mail.Send", True, "send(), send_and_save(), reply(), reply_all(), forward()"),
    Permission(
        "Calendars.ReadWrite", False, "optional: CalendarItem and calendar.view()", ("Calendars.Read",)
    ),
    Permission("Contacts.ReadWrite", False, "optional: Contact and account.contacts", ("Contacts.Read",)),
    Permission(
        "MailboxSettings.ReadWrite", False, "optional: account.oof_settings and account.rules",
        ("MailboxSettings.Read",),
    ),
    Permission("Place.Read.All", False, "optional: account.protocol.get_roomlists() and get_rooms()", ()),
    Permission("User.Read.All", False, "optional: account.protocol.resolve_names()", ("User.ReadBasic.All",)),
    Permission(
        "GroupMember.Read.All", False, "optional: account.protocol.expand_dl(), groups in resolve_names()",
        (),
    ),
    Permission(
        "Tasks.ReadWrite.All", False, "optional: account.tasks (Microsoft To Do)", ("Tasks.Read.All",)
    ),
)


class UsageError(Exception):
    """Bad command-line input: exit code 2."""


# --- argparse ------------------------------------------------------------------------------------

DESCRIPTION = """\
Check that an Entra ID app registration can use ewsgraph with a mailbox: gets an app-only token,
reads the application permissions (roles) in it, makes one read request to the mailbox and
explains every problem with its fix. It changes nothing and sends no mail."""

EPILOG = f"""\
credentials:
  client secret   set {ENV_SECRET} to the secret's Value (preferred), or pass --client-secret
  certificate     --certificate PEM file with the private key, ideally with the certificate too;
                  --thumbprint (SHA-1, as Entra ID shows it) when the PEM has no certificate;
                  {ENV_PASSPHRASE} for an encrypted key

exit codes:
  0  ready: no problem found and nothing left to check
  1  problems found: each one is printed with its fix (items "To check" may be listed too)
  2  usage error
  3  could not verify: no problem found, but items "To check" remain: permissions that tokens
     cannot show (RBAC for Applications), each with the command that checks it

The summary line gives the same verdict and code, e.g.
  Result: could not verify (exit code 3). No problem found, but 1 thing could not be ...

The output contains no secret and no token: send it as is to support."""


def register(subparsers: Any) -> argparse.ArgumentParser:
    parser = subparsers.add_parser(
        "doctor",
        help="check the app registration, its permissions and access to a mailbox",
        description=DESCRIPTION,
        epilog=EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--tenant-id", required=True, metavar="TENANT",
        help="Directory (tenant) ID GUID or the tenant's primary domain",
    )
    parser.add_argument(
        "--client-id", required=True, metavar="CLIENT_ID",
        help="Application (client) ID of the app registration",
    )
    parser.add_argument(
        "--mailbox", required=True, metavar="ADDRESS",
        help="SMTP address of a mailbox the app must reach",
    )
    secret_or_cert = parser.add_mutually_exclusive_group()
    secret_or_cert.add_argument(
        "--client-secret", metavar="SECRET",
        help=f"client secret value; prefer {ENV_SECRET}: a secret on the command line stays in the "
        "shell history and is visible in the process list",
    )
    secret_or_cert.add_argument(
        "--certificate", metavar="PEM_PATH", help="PEM file with the certificate's private key"
    )
    parser.add_argument(
        "--thumbprint", metavar="SHA1", help="certificate thumbprint (SHA-1), with --certificate"
    )
    parser.set_defaults(func=run)
    return parser


# --- output --------------------------------------------------------------------------------------


class _Report:
    """Collects problems, checks and notes. Every text is redacted whole before it is wrapped or
    split into lines, so neither the width nor a line break can cut a secret out of reach."""

    def __init__(self, out: TextIO, secrets: list[str]):
        self.out = out
        self.secrets = list(secrets)
        self.problems: list[tuple[str, str]] = []  # (what, fix)
        self.checks: list[tuple[str, str]] = []  # (what, how): what the token cannot show
        self.notes: list[str] = []

    def redact(self, text: str) -> str:
        return redact(text, self.secrets)

    def line(self, text: str = "") -> None:
        self.out.write(self.redact(text) + "\n")

    def status(self, label: str, text: str) -> None:
        self.wrapped(text, f"  {label:<9}", " " * 11)

    def wrapped(self, text: str, first: str, rest: str) -> None:
        text = self.redact(text)  # the complete text: before any split or wrap
        for paragraph in text.split("\n"):
            self.out.write(textwrap.fill(paragraph, _WIDTH, initial_indent=first, subsequent_indent=rest,
                                         break_on_hyphens=False, break_long_words=False) + "\n")
            first = rest

    def problem(self, what: str, fix: str) -> None:
        self.problems.append((what, fix))

    def check(self, what: str, how: str) -> None:
        self.checks.append((what, how))

    def note(self, text: str) -> None:
        self.notes.append(text)


# --- fixes ---------------------------------------------------------------------------------------


def _consent_fix(client_id: str, permissions: list[str]) -> str:
    names = " and ".join(permissions)
    return (
        "In the Microsoft Entra admin center: App registrations > the app with Application (client) "
        f"ID {client_id} > API permissions > Add a permission > Microsoft Graph > Application "
        f"permissions > select {names} > Add permissions. Then press 'Grant admin consent for "
        "<your organization>' (needs a Global Administrator or Privileged Role Administrator). "
        "Delegated permissions do not count, nor do permissions under 'Office 365 Exchange Online' "
        "(full_access_as_app, EWS.AccessAsApp): those are for EWS. A new consent can take a few "
        "minutes to reach new tokens; then run ewsgraph doctor again."
    )


def _rbac_steps(client_id: str, mailbox: str) -> str:
    return (
        "RBAC for Applications, in Exchange Online PowerShell: "
        f"New-ServicePrincipal -AppId {client_id} -ObjectId <object ID of the "
        f"Enterprise application>; New-ManagementRoleAssignment -App {client_id} -Role <role> "
        "-CustomResourceScope <scope> (or -RecipientAdministrativeUnitScope) for the roles "
        '"Application Mail.ReadWrite" and "Application Mail.Send"; '
        f"then check: Test-ServicePrincipalAuthorization -Identity {client_id} -Resource {mailbox}. "
        "Role assignment changes take 30 minutes to 2 hours to apply."
    )


_ADD_UP = (
    "Entra ID grants and RBAC for Applications add up: a Mail permission granted in Entra ID reaches "
    "every mailbox in the tenant, and no RBAC scope narrows it. To limit the app to some mailboxes, "
    "remove the Mail permissions from the app's API permissions in Entra ID and grant them with RBAC "
    "for Applications only."
)


def _graph_detail(exc: errors.GraphHTTPError, redact_text: Callable[[str], str]) -> str:
    """'HTTP 403 ErrorAccessDenied: <Graph message>; request-id ..., date ...' for support.

    A raw body is redacted before it is cut to 300 characters: a cut would leave a secret's prefix
    that no longer matches the secret."""
    message = ""
    body = exc.body
    if isinstance(body, dict) and isinstance(body.get("error"), dict):
        message = str(body["error"].get("message") or "")
    elif isinstance(body, str):
        message = redact_text(body)[:300]
    text = f"HTTP {exc.status}" + (f" {exc.code}" if exc.code else "") + (f": {message}" if message else "")
    extra = []
    if exc.request_id:
        extra.append(f"request-id {exc.request_id}")
    date = next((v for k, v in exc.headers.items() if k.lower() == "date"), None)
    if date:
        extra.append(f"date {date}")
    return text + (f" ({', '.join(extra)})" if extra else "")


# --- inputs --------------------------------------------------------------------------------------


def _load_certificate(path: str, thumbprint: str | None, passphrase: str | None) -> dict[str, Any]:
    try:
        raw = Path(path).read_bytes()
    except OSError as exc:
        raise UsageError(f"cannot read --certificate {path}: {exc.strerror or exc}") from None
    convert = "Convert a .pfx with: openssl pkcs12 -in cert.pfx -out cert.pem -nodes"
    try:
        text = raw.decode("ascii")
    except UnicodeDecodeError:
        raise UsageError(f"--certificate {path} is not a PEM text file (a .pfx?). {convert}") from None
    keys, certs = [], []
    for match in _PEM_BLOCK.finditer(text):
        if match.group(1) in _KEY_LABELS:
            keys.append(match.group(0))
        elif match.group(1) == "CERTIFICATE":
            certs.append(match.group(0))
    if len(keys) != 1:
        found = "no private key" if not keys else f"{len(keys)} private keys"
        raise UsageError(
            f"--certificate {path} has {found}: it must hold exactly one PEM private key "
            f"('-----BEGIN PRIVATE KEY-----'), ideally followed by its certificate. {convert}"
        )
    certificate: dict[str, Any] = {"private_key": keys[0]}
    if certs:
        certificate["public_certificate"] = certs[0]
    if thumbprint:
        certificate["thumbprint"] = thumbprint
    if passphrase:
        certificate["passphrase"] = passphrase
    return certificate


def _credential_inputs(
    args: argparse.Namespace, env: Mapping[str, str], report_notes: list[str]
) -> tuple[dict[str, Any], str, list[str]]:
    """(keyword arguments for the credentials, a description of the source, values to redact)."""
    env_secret = env.get(ENV_SECRET) or None
    if args.certificate:
        passphrase = env.get(ENV_PASSPHRASE) or None
        certificate = _load_certificate(args.certificate, args.thumbprint, passphrase)
        if env_secret:
            report_notes.append(f"{ENV_SECRET} is set but not used: --certificate was given.")
        secrets = [certificate["private_key"], *([passphrase] if passphrase else [])]
        return {"certificate": certificate}, f"certificate from {args.certificate}", secrets
    if args.thumbprint:
        raise UsageError("--thumbprint needs --certificate")
    if args.client_secret is not None:
        if not args.client_secret.strip():
            raise UsageError("--client-secret is empty")
        report_notes.append(
            f"--client-secret leaves the secret in the shell history; set {ENV_SECRET} instead."
        )
        secret = args.client_secret
        return {"client_secret": secret}, "client secret from --client-secret", [secret]
    if env_secret:
        if not env_secret.strip():
            raise UsageError(f"{ENV_SECRET} is blank")
        return {"client_secret": env_secret}, f"client secret from {ENV_SECRET}", [env_secret]
    raise UsageError(
        f"no credential: set {ENV_SECRET} to the client secret's Value, or pass --certificate PEM_PATH"
    )


# --- run -----------------------------------------------------------------------------------------


def run(
    args: argparse.Namespace,
    *,
    env: Mapping[str, str] | None = None,
    credentials_factory: Callable[..., Any] | None = None,
    http_client: Any = None,
    out: TextIO | None = None,
    err: TextIO | None = None,
) -> int:
    """Run the checks for parsed ``args``; returns the exit code."""
    env = os.environ if env is None else env
    out = sys.stdout if out is None else out
    err = sys.stderr if err is None else err
    if credentials_factory is None:
        from ..auth import OAuth2Credentials

        credentials_factory = OAuth2Credentials
    # The report says everything; without this, Python's last-resort handler would also print the
    # library's own warnings (e.g. "token has no roles", wrong for RBAC for Applications) to stderr.
    library_log = logging.getLogger("ewsgraph")
    if not any(isinstance(h, logging.NullHandler) for h in library_log.handlers):
        library_log.addHandler(logging.NullHandler())

    notes: list[str] = []
    # Known before any check, so that even a usage error cannot print them.
    secrets = [v for v in (args.client_secret, env.get(ENV_SECRET), env.get(ENV_PASSPHRASE)) if v]
    try:
        if "@" not in args.mailbox:
            raise UsageError(f"--mailbox {args.mailbox!r} is not an e-mail address")
        kwargs, source, used = _credential_inputs(args, env, notes)
        secrets.extend(used)
        try:
            credentials = credentials_factory(args.client_id, tenant_id=args.tenant_id, **kwargs)
        except (TypeError, ValueError) as exc:
            raise UsageError(str(exc)) from None
    except UsageError as exc:
        _Report(err, secrets).line(f"ewsgraph doctor: error: {exc}")
        return EXIT_USAGE

    report = _Report(out, secrets)
    report.notes.extend(notes)
    _header(report, args, source)
    got_token, roles = _check_token(report, credentials)
    if got_token:
        outcome = _probe(report, args, credentials, roles, http_client)
        _verdict(report, args, roles, outcome)
    _summary(report)
    return _exit_code(report)


def _exit_code(report: _Report) -> int:
    """1 when there is a problem (whatever else), else 3 when something is left to check, else 0."""
    if report.problems:
        return EXIT_PROBLEMS
    return EXIT_UNVERIFIED if report.checks else EXIT_OK


def _header(report: _Report, args: argparse.Namespace, source: str) -> None:
    from .. import __version__

    report.line(f"ewsgraph doctor (ewsgraph {__version__}, Python {platform.python_version()})")
    report.line(f"  tenant   {args.tenant_id}")
    report.line(f"  app      {args.client_id} ({source})")
    report.line(f"  mailbox  {args.mailbox}")


def _check_token(report: _Report, credentials: Any) -> tuple[bool, list[str] | None]:
    """Step 1. Returns (got a token, its roles or None when they cannot be read)."""
    from ..auth import token_claims

    report.line()
    report.line("[1/3] Token from Microsoft Entra ID")
    try:
        token = credentials.get_token()
    except errors.AuthenticationError as exc:
        report.status("FAILED", str(exc))
        ids = [f"{label} {value}" for label, value in (("Trace ID", exc.trace_id),
                                                      ("Correlation ID", exc.correlation_id)) if value]
        if ids:
            report.status("", "Entra ID sign-in logs: " + ", ".join(ids))
        report.problem("Entra ID refused to issue a token.", exc.hint or "see the message above.")
        _skip_rest(report)
        return False, None
    except errors.TransportError as exc:
        report.status("FAILED", f"could not reach Microsoft Entra ID: {exc}")
        report.problem(
            "Microsoft Entra ID (login.microsoftonline.com) could not be reached.",
            "check the network, the proxy (HTTPS_PROXY) and the firewall of this machine, then run "
            "ewsgraph doctor again.",
        )
        _skip_rest(report)
        return False, None
    report.secrets.append(token)

    try:
        claims = token_claims(token)
    except ValueError:
        report.status("WARN", "got a token, but it is not a JWT, so its permissions cannot be read")
        report.problem(
            "The token's application permissions (roles) cannot be read.",
            "Entra ID issues JWT access tokens for Microsoft Graph; check that the credentials are "
            "for login.microsoftonline.com.",
        )
        return True, None
    audience, tenant, expiry = claims["aud"], claims["tid"], claims["exp"]
    try:
        expires = dt.datetime.fromtimestamp(expiry, dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    except (TypeError, ValueError, OverflowError, OSError):
        expires = "unknown"
    if audience not in GRAPH_AUDIENCES:
        report.status("FAILED", f"the token is for {audience!r}, not for Microsoft Graph")
        report.problem(
            f"The token's audience is {audience!r}, not https://graph.microsoft.com.",
            "ewsgraph asks for https://graph.microsoft.com/.default; an access_token from elsewhere "
            "must be requested for that scope.",
        )
    else:
        report.status("OK", f"token for Microsoft Graph, tenant {tenant or 'unknown'}, expires {expires}")
    roles = claims["roles"]
    report.status("roles", ", ".join(sorted(roles)) if roles else "(none: the token carries no "
                  "application permissions)")
    return True, roles


def _skip_rest(report: _Report) -> None:
    report.line()
    report.line("[2/3] Mailbox probe: skipped, no token")
    report.line("[3/3] Application permissions: skipped, no token")


def _probe(
    report: _Report, args: argparse.Namespace, credentials: Any, roles: list[str] | None, http_client: Any
) -> str:
    """Step 2: one read request to the mailbox. Returns PROBE_OK, PROBE_NO_READ_ACCESS or PROBE_FAILED."""
    from ..account import Account
    from ..configuration import Configuration
    from ..transport import FailFast, HttpTransport

    transport = HttpTransport(credentials, retry_policy=FailFast(), http_client=http_client)
    account = Account(args.mailbox, config=Configuration(credentials=credentials, transport=transport))
    path = f"{account.mailbox_path}/mailFolders/inbox"
    report.line()
    report.line(f"[2/3] Mailbox probe: GET {path}?$select={PROBE_SELECT}")
    request = GraphRequest(
        "GET", path, params={"$select": PROBE_SELECT}, mailbox=account.primary_smtp_address
    )
    try:
        response = transport.send(request)
    except errors.AuthenticationError as exc:
        report.status("FAILED", f"no new token after Graph refused the first one: {exc}")
        report.problem("Entra ID refused to issue a new token.", exc.hint or "see the message above.")
        return PROBE_FAILED
    except errors.GraphHTTPError as exc:
        report.status("FAILED", _graph_detail(exc, report.redact))
        return PROBE_NO_READ_ACCESS if _explain_graph_error(report, args, exc, roles) else PROBE_FAILED
    except errors.RateLimitError as exc:  # not with FailFast, kept for a custom transport
        report.status("FAILED", str(exc))
        report.problem("Graph is throttling this app and mailbox.", "wait a few minutes and run again.")
        return PROBE_FAILED
    except errors.TransportError as exc:
        report.status("FAILED", f"could not reach Microsoft Graph: {exc}")
        report.problem(
            "Microsoft Graph (graph.microsoft.com) could not be reached.",
            "check the network, the proxy (HTTPS_PROXY) and the firewall of this machine.",
        )
        return PROBE_FAILED
    finally:
        transport.close()
    body = response.json if isinstance(response.json, dict) else {}
    count = body.get("totalItemCount")
    report.status("OK", "the mailbox answered" + (f": {count} messages in the inbox" if count is not None
                                                 else ""))
    return PROBE_OK


def _mail_roles(roles: list[str] | None) -> list[str]:
    return sorted(r for r in roles or [] if r.startswith("Mail."))


def _explain_graph_error(
    report: _Report, args: argparse.Namespace, exc: errors.GraphHTTPError, roles: list[str] | None
) -> bool:
    """Adds the problem for a failed probe. True when it proves the app cannot read the mailbox:
    a 403, not from an Application Access Policy, with no Mail read role in the token (Entra ID grants
    reach every mailbox, so with one the 403 has another cause)."""
    client_id, mailbox = args.client_id, args.mailbox
    mail_roles = _mail_roles(roles)
    read_roles = [r for r in mail_roles if r in READ_ROLES]
    code = exc.code or ""
    message = str(exc)

    if code == "ErrorInvalidUser" or (exc.status == 404 and code in ("ResourceNotFound", "UserNotFound")):
        report.problem(
            f"No mailbox {mailbox} exists in this tenant.",
            f"check the address: use the mailbox's primary SMTP address, in tenant {args.tenant_id}.",
        )
    elif code == "MailboxNotEnabledForRESTAPI":
        report.problem(
            f"{mailbox} exists, but Graph cannot open its mailbox.",
            "the user has no Exchange Online license, the mailbox is on-premises (Graph reaches only "
            "Exchange Online mailboxes), or it is inactive or soft-deleted. Assign a license that "
            "includes Exchange Online and wait until the mailbox is provisioned.",
        )
    elif exc.status == 404:
        report.problem(
            f"Graph found no mailbox {mailbox}.",
            "check the address (primary SMTP address), that the user exists in this tenant and has "
            "an Exchange Online license, and that the mailbox is not on-premises.",
        )
    elif exc.status == 401:
        if roles is not None and not roles:
            fix = ("the token carries no application permission. If the app's mail access is meant to "
                   "come from RBAC for Applications, follow 'To check' below; otherwise grant the "
                   "permissions in Entra ID: " + _consent_fix(client_id, ["Mail.ReadWrite", "Mail.Send"]))
        else:
            fix = ("check that the app is enabled in this tenant (Enterprise applications > the app > "
                   "Properties > Enabled for users to sign-in) and that this machine's clock is right.")
        report.problem("Microsoft Graph rejected the token (401).", fix)
    elif exc.status == 403:
        if "accesspolicy" in message.replace(" ", "").lower():
            report.problem(
                f"An Application Access Policy blocks the app from {mailbox}.",
                f"check with Test-ApplicationAccessPolicy -Identity {mailbox} -AppId {client_id}. Add "
                "the mailbox to the policy's group, or replace the policy with "
                + _rbac_steps(client_id, mailbox),
            )
        elif read_roles:
            report.problem(
                f"Graph refused access to {mailbox} although the token has {', '.join(mail_roles)}.",
                "an RBAC for Applications scope cannot be what blocks it: Entra ID grants and RBAC "
                "add up, and a Mail permission granted in Entra ID reaches every mailbox. Look for an "
                "Application Access Policy (the older mechanism, which does restrict Entra ID grants): "
                f"Test-ApplicationAccessPolicy -Identity {mailbox} -AppId {client_id}. If the "
                "permission was granted only minutes ago, wait and run ewsgraph doctor again.",
            )
        elif roles is None:
            report.problem(
                f"Graph refused access to {mailbox} (403).",
                "the token's permissions are unknown. Grant them in Entra ID: "
                + _consent_fix(client_id, ["Mail.ReadWrite", "Mail.Send"])
                + "\nIf access is meant to come from RBAC for Applications instead, this mailbox is "
                "outside the scope of the role assignments. Check and fix the setup of "
                + _rbac_steps(client_id, mailbox),
            )
        else:
            has = f"has only {', '.join(mail_roles)}" if mail_roles else "has no Mail permission"
            report.problem(
                f"The app cannot read {mailbox} (403): Mail.ReadWrite is missing for this mailbox. The "
                f"token {has}, and RBAC for Applications grants no read access to it (or the role "
                "assignment has not applied yet).",
                "grant Mail.ReadWrite in Entra ID, where it reaches every mailbox: "
                + _consent_fix(client_id, ["Mail.ReadWrite"])
                + "\nOr, to limit the app to some mailboxes, grant it with RBAC for Applications and "
                "make sure this mailbox is inside the scope: " + _rbac_steps(client_id, mailbox),
            )
            return True
    elif isinstance(exc, errors.ErrorServerBusy):
        wait = f" (Graph asked to wait {exc.back_off:g} s)" if exc.back_off is not None else ""
        report.problem(f"Graph is throttling this app and mailbox{wait}.", "wait and run again.")
    elif exc.status >= 500:
        report.problem("Microsoft Graph had an internal error.", "run ewsgraph doctor again later.")
    else:
        report.problem(f"Graph answered HTTP {exc.status} to the probe.", "see the message above.")
    return False


def _verdict(report: _Report, args: argparse.Namespace, roles: list[str] | None, outcome: str) -> None:
    """Step 3: compare the roles with what ewsgraph v0.1 needs.

    The token shows Entra ID grants only; RBAC for Applications adds to them unseen. So a role absent
    from the token is MISSING only on evidence (PROBE_NO_READ_ACCESS, for Mail.ReadWrite); otherwise
    it is UNSEEN and goes to "To check", never "not granted".
    """
    report.line()
    report.line("[3/3] Application permissions ewsgraph v0.1 needs")
    if roles is None:
        report.status("UNKNOWN", "the token's roles could not be read")
        return
    granted = set(roles)
    unseen = []
    for perm in V01_PERMISSIONS:
        weaker = [w for w in perm.weaker if w in granted]
        label_text = f"{perm.name:<25}  {perm.used_for}"
        only = f"; the token has only {', '.join(weaker)}" if weaker else ""
        not_in_token = f" (not in the token; may come from RBAC for Applications{only})"
        if perm.name in granted:
            report.status("OK", label_text)
        elif perm.name == "Mail.ReadWrite" and outcome == PROBE_NO_READ_ACCESS:
            report.status("MISSING", label_text + " (Graph refused to read this mailbox: see the problem)")
        elif not perm.required:
            report.status("WARN", label_text + not_in_token)
        else:
            report.status("UNSEEN", label_text + not_in_token)
            unseen.append(perm.name)
    if unseen:
        _check_unseen(report, args, unseen, read_ok=outcome == PROBE_OK)
    if _mail_roles(roles):
        report.note(_ADD_UP)


def _check_unseen(report: _Report, args: argparse.Namespace, unseen: list[str], *, read_ok: bool) -> None:
    client_id, mailbox = args.client_id, args.mailbox
    one = len(unseen) == 1
    names = " and ".join(unseen)
    rbac_roles = " and ".join(f'"Application {name}"' for name in unseen)
    what = (f"{names} {'is' if one else 'are'} not in the token; {'it' if one else 'they'} may come from "
            "RBAC for Applications in Exchange Online, which tokens never show.")
    if read_ok and "Mail.ReadWrite" in unseen:
        what += " The mailbox answered, but the probe proves read access only."
    how = (
        f"in Exchange Online PowerShell run Test-ServicePrincipalAuthorization -Identity {client_id} "
        f"-Resource {mailbox}: it must list {rbac_roles} with InScope True. If "
        f"{'it is' if one else 'one is'} not listed, assign it with RBAC for Applications "
        f"(New-ManagementRoleAssignment -App {client_id} -Role <role> -CustomResourceScope <scope>; "
        "changes take 30 minutes to 2 hours to apply), or grant it in Entra ID, where it reaches every "
        "mailbox: " + _consent_fix(client_id, unseen)
    )
    report.check(what, how)


def _summary(report: _Report) -> None:
    """The verdict first, with its exit code, so that a reader of a pasted output and a script that
    greps it both tell 'ready' from 'could not verify': ``Result: <verdict> (exit code N).``"""
    report.line()
    code = _exit_code(report)
    count, checks = len(report.problems), len(report.checks)
    things = f"{checks} thing{'s' if checks != 1 else ''}"
    if code == EXIT_PROBLEMS:
        detail = (f"{count} problem, with its fix below" if count == 1
                  else f"{count} problems, each with its fix below")
        detail += f"; also {things} to check." if checks else "."
    elif code == EXIT_UNVERIFIED:
        detail = f"No problem found, but {things} could not be checked from here: see 'To check' below."
    else:
        detail = "No problem found and nothing left to check."
    # The head is under 40 characters, so at _WIDTH it never wraps: the first line holds both.
    report.wrapped(f"Result: {VERDICTS[code]} (exit code {code}). {detail}", "", "")
    for index, (what, fix) in enumerate(report.problems, start=1):
        report.line()
        report.wrapped(what, f"Problem {index}: ", "  ")
        report.wrapped(fix[:1].upper() + fix[1:], "  Fix: ", "  ")
    for index, (what, how) in enumerate(report.checks, start=1):
        report.line()
        report.wrapped(what, f"To check {index}: ", "  ")
        report.wrapped(how[:1].upper() + how[1:], "  How: ", "  ")
    if report.notes:
        report.line()
        report.line("Notes:")
        for note in report.notes:
            report.wrapped(note, "  - ", "    ")
    report.line()
    report.line("This output contains no secret and no token: send it as is to support if you need help.")
