"""Stream DR: `ewsgraph doctor`, offline (fake credentials or fake MSAL, httpx.MockTransport)."""

from __future__ import annotations

import base64
import datetime as dt
import io
import json
import re
import time

import httpx
import msal
import pytest

from ewsgraph import errors
from ewsgraph.cli import build_parser, doctor, main

TENANT = "contoso.onmicrosoft.com"
TID = "72f988bf-86f1-41af-91ab-2d7cd011db47"
CLIENT = "11111111-2222-3333-4444-555555555555"
MAILBOX = "user@contoso.com"
SECRET = "Xy7~verySecretValue.0123456789abcdef"
ALL_ROLES = ["Mail.ReadWrite", "Mail.Send", "Calendars.ReadWrite", "Contacts.ReadWrite",
             "MailboxSettings.ReadWrite", "Place.Read.All", "User.Read.All", "GroupMember.Read.All",
             "Tasks.ReadWrite.All"]


def make_jwt(**claims) -> str:
    def seg(obj) -> str:
        return base64.urlsafe_b64encode(json.dumps(obj).encode()).rstrip(b"=").decode()

    return f"{seg({'alg': 'RS256', 'typ': 'JWT'})}.{seg(claims)}.c2lnbmF0dXJl"


def graph_token(roles, **extra) -> str:
    claims = {"roles": roles, "tid": TID, "aud": "https://graph.microsoft.com",
              "exp": int(time.time()) + 3600}
    claims.update(extra)
    return make_jwt(**claims)


class FakeCredentials:
    """Stands in for OAuth2Credentials; records how doctor built it."""

    instances: list = []

    def __init__(self, client_id, client_secret=None, tenant_id=None, *, certificate=None,
                 token="", error=None):
        self.client_id, self.tenant_id = client_id, tenant_id
        self.client_secret, self.certificate = client_secret, certificate
        self.token, self.error = token, error
        self.calls = []
        FakeCredentials.instances.append(self)

    def get_token(self, force_refresh=False, rejected_token=None):
        self.calls.append((force_refresh, rejected_token))
        if self.error is not None:
            raise self.error
        return self.token


def factory(token="", error=None):
    def build(*args, **kwargs):
        return FakeCredentials(*args, token=token, error=error, **kwargs)

    return build


def graph_client(*responses, seen=None):
    """httpx client answering the probe with the given (status, json) pairs, in order."""
    queue = list(responses)
    seen = seen if seen is not None else []

    def handler(request: httpx.Request) -> httpx.Response:
        seen.append(request)
        if isinstance(queue[0], Exception):
            raise queue.pop(0)
        status, body = queue.pop(0) if len(queue) > 1 else queue[0]
        return httpx.Response(status, json=body, headers={"request-id": "req-1"})

    return httpx.Client(transport=httpx.MockTransport(handler))


def parse(*extra, mailbox=MAILBOX):
    argv = ["doctor", "--tenant-id", TENANT, "--client-id", CLIENT, "--mailbox", mailbox, *extra]
    return build_parser().parse_args(argv)


def flat(text: str) -> str:
    """Output with every whitespace run (line wraps, column padding) collapsed to one space."""
    return " ".join(text.split())


def run(args, *, env=None, token=None, error=None, client=None, credentials_factory=None):
    """(exit code, stdout, stderr), both whitespace-normalised with flat()."""
    out, err = io.StringIO(), io.StringIO()
    code = doctor.run(
        args,
        env={doctor.ENV_SECRET: SECRET} if env is None else env,
        credentials_factory=credentials_factory or factory(token or "", error),
        http_client=client,
        out=out,
        err=err,
    )
    return code, flat(out.getvalue()), flat(err.getvalue())


def ok_inbox(count=42):
    return (200, {"id": "inbox-id", "totalItemCount": count})


def assert_clean(text, *also):
    for secret in (SECRET, *also):
        assert secret not in text


# --- registration and usage errors ---------------------------------------------------------------


def test_registered_in_the_cli():
    args = parse()
    assert args.func is doctor.run
    assert (args.tenant_id, args.client_id, args.mailbox) == (TENANT, CLIENT, MAILBOX)


@pytest.mark.parametrize(
    "argv",
    [["doctor"], ["doctor", "--tenant-id", TENANT, "--client-id", CLIENT],
     ["doctor", "--tenant-id", TENANT, "--client-id", CLIENT, "--mailbox", MAILBOX,
      "--client-secret", "x", "--certificate", "c.pem"]],
)
def test_argparse_usage_errors_exit_2(argv, capsys):
    with pytest.raises(SystemExit) as info:
        main(argv)
    assert info.value.code == 2


def test_no_credential_is_a_usage_error():
    code, out, err = run(parse(), env={})
    assert code == doctor.EXIT_USAGE and out == ""
    assert doctor.ENV_SECRET in err and "--certificate" in err


@pytest.mark.parametrize(
    "extra,env,needle",
    [(["--thumbprint", "AB" * 20], {doctor.ENV_SECRET: SECRET}, "--thumbprint needs --certificate"),
     (["--client-secret", "  "], {}, "--client-secret is empty"),
     ([], {doctor.ENV_SECRET: "   "}, "is blank")],
)
def test_bad_credential_inputs_are_usage_errors(extra, env, needle):
    code, out, err = run(parse(*extra), env=env)
    assert code == doctor.EXIT_USAGE and needle in err and out == ""


def test_mailbox_must_be_an_address():
    code, _, err = run(parse(mailbox="not-an-address"))
    assert code == doctor.EXIT_USAGE and "not an e-mail address" in err


def test_invalid_tenant_from_real_credentials_is_a_usage_error():
    args = build_parser().parse_args(
        ["doctor", "--tenant-id", "https://login.microsoftonline.com/x", "--client-id", CLIENT,
         "--mailbox", MAILBOX])
    code, out, err = run(args, credentials_factory=doctor_default_factory())
    assert code == doctor.EXIT_USAGE and "tenant_id" in err
    assert_clean(err)


def doctor_default_factory():
    from ewsgraph.auth import OAuth2Credentials

    return OAuth2Credentials


# --- all good ------------------------------------------------------------------------------------


def test_all_good_exits_0():
    token = graph_token(ALL_ROLES)
    seen = []
    code, out, err = run(parse(), token=token, client=graph_client(ok_inbox(42), seen=seen))
    assert code == doctor.EXIT_OK, out
    assert "Result: ready (exit code 0). No problem found and nothing left to check." in out
    assert "42 messages in the inbox" in out
    for name in ALL_ROLES:
        assert f"OK {name}" in out
    (request,) = seen
    assert request.method == "GET"
    assert request.url.path == f"/v1.0/users/{MAILBOX}/mailFolders/inbox"
    assert request.url.params["$select"] == "id,totalItemCount"
    assert request.headers["Authorization"] == f"Bearer {token}"
    assert TID in out and "add up" in out  # the Entra-vs-RBAC note
    assert_clean(out + err, token)
    instance = FakeCredentials.instances[-1]
    assert (instance.client_id, instance.tenant_id, instance.client_secret) == (CLIENT, TENANT, SECRET)


def test_missing_calendar_permission_is_only_a_warning():
    code, out, _ = run(parse(), token=graph_token(["Mail.ReadWrite", "Mail.Send"]),
                       client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_OK
    assert ("WARN Calendars.ReadWrite optional: CalendarItem and calendar.view() (not in the token; "
            "may come from RBAC for Applications)") in out
    assert "not granted" not in out and "To check" not in out


# --- permissions: the token shows Entra ID grants only (P7) ----------------------------------------
# RBAC for Applications grants never appear in a token, and Entra ID and RBAC grants add up. A role
# absent from the token is "not in the token; may come from RBAC for Applications" (To check, with
# Test-ServicePrincipalAuthorization); MISSING needs evidence: a 403 on the probe without a read role.

NOT_IN_TOKEN = "(not in the token; may come from RBAC for Applications"
SPA_CHECK = f"Test-ServicePrincipalAuthorization -Identity {CLIENT} -Resource {MAILBOX}"
READWRITE_LINE = "Mail.ReadWrite read, save, update, move and delete messages; attachments"


def assert_never_not_granted(out):
    assert "not granted" not in out and "are missing" not in out


def test_mail_send_absent_from_a_token_with_mail_roles_is_to_check_not_missing():
    code, out, _ = run(parse(), token=graph_token(["Mail.ReadWrite"]), client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_UNVERIFIED
    assert "OK Mail.ReadWrite" in out
    assert f"UNSEEN Mail.Send send(), send_and_save(), reply(), reply_all(), forward() {NOT_IN_TOKEN})" in out
    assert "MISSING" not in out and "Problem 1" not in out
    assert_never_not_granted(out)
    assert "could not be checked from here" in out
    assert "To check 1: Mail.Send is not in the token; it may come from RBAC for Applications" in out
    assert f'{SPA_CHECK}: it must list "Application Mail.Send" with InScope True' in out
    # the Entra ID way stays available, with the warning that it reaches every mailbox
    assert "where it reaches every mailbox" in out and "Application permissions > select Mail.Send" in out


def test_mail_read_instead_of_mail_readwrite_is_to_check():
    code, out, _ = run(parse(), token=graph_token(["Mail.Read", "Mail.Send"]),
                       client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_UNVERIFIED
    assert "UNSEEN Mail.ReadWrite" in out
    assert f"{NOT_IN_TOKEN}; the token has only Mail.Read)" in out
    assert "MISSING" not in out
    assert_never_not_granted(out)
    assert "To check 1: Mail.ReadWrite is not in the token" in out and "read access only" in out


def test_mixed_entra_mail_read_and_rbac_readwrite_send():
    """Entra ID grants Mail.Read (in the token); RBAC grants Mail.ReadWrite and Mail.Send (unseen)."""
    code, out, _ = run(parse(), token=graph_token(["Mail.Read"]), client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_UNVERIFIED
    assert "roles Mail.Read" in out and "42 messages in the inbox" in out
    assert f"UNSEEN {READWRITE_LINE} {NOT_IN_TOKEN}" in out
    assert f"UNSEEN Mail.Send send(), send_and_save(), reply(), reply_all(), forward() {NOT_IN_TOKEN})" in out
    assert "MISSING" not in out and "Problem" not in out
    assert_never_not_granted(out)
    assert "To check 1: Mail.ReadWrite and Mail.Send are not in the token; they may come from RBAC" in out
    assert f'{SPA_CHECK}: it must list "Application Mail.ReadWrite" and "Application Mail.Send"' in out
    assert "add up" in out  # Entra's Mail.Read reaches every mailbox whatever the RBAC scope


def test_empty_roles_and_403():
    body = {"error": {"code": "ErrorAccessDenied",
                      "message": "Access is denied. Check credentials and try again."}}
    code, out, _ = run(parse(), token=graph_token([]), client=graph_client((403, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "(none: the token carries no application permissions)" in out
    assert "HTTP 403 ErrorAccessDenied: Access is denied" in out and "request-id req-1" in out
    # the 403 proves the app cannot read this mailbox from any source: Mail.ReadWrite is missing
    assert "MISSING Mail.ReadWrite" in out
    assert (f"Problem 1: The app cannot read {MAILBOX} (403): Mail.ReadWrite is missing for this "
            "mailbox") in out
    assert "select Mail.ReadWrite > Add permissions" in out
    assert "Grant admin consent" in out and "full_access_as_app" in out
    # ... but a read probe says nothing about sending
    assert "MISSING Mail.Send" not in out
    assert f"UNSEEN Mail.Send send(), send_and_save(), reply(), reply_all(), forward() {NOT_IN_TOKEN})" in out
    assert "To check 1: Mail.Send is not in the token" in out
    assert SPA_CHECK in out
    assert_never_not_granted(out)
    assert ("Result: problems found (exit code 1). 1 problem, with its fix below; also 1 thing to "
            "check.") in out


def test_empty_roles_but_mailbox_answers_means_rbac_for_applications():
    code, out, _ = run(parse(), token=graph_token([]), client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_UNVERIFIED
    assert f"UNSEEN {READWRITE_LINE} {NOT_IN_TOKEN})" in out
    assert f"UNSEEN Mail.Send send(), send_and_save(), reply(), reply_all(), forward() {NOT_IN_TOKEN})" in out
    assert "MISSING" not in out
    assert_never_not_granted(out)
    assert "To check 1: Mail.ReadWrite and Mail.Send are not in the token" in out
    assert SPA_CHECK in out and "read access only" in out
    assert "add up" not in out  # no Entra ID Mail grant to warn about


def test_mail_send_only_and_403_is_no_read_access():
    """Mail.Send does not let GET mailFolders through, so this 403 is evidence, not an access policy."""
    body = {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
    code, out, _ = run(parse(), token=graph_token(["Mail.Send"]), client=graph_client((403, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "although the token has" not in out
    assert "OK Mail.Send" in out and "MISSING Mail.ReadWrite" in out
    assert f"The app cannot read {MAILBOX} (403)" in out and "The token has only Mail.Send" in out
    assert "To check" not in out


def test_no_roles_and_a_probe_that_proves_nothing_is_not_missing():
    body = {"error": {"code": "ErrorInvalidUser", "message": "The requested user is invalid."}}
    code, out, _ = run(parse(), token=graph_token([]), client=graph_client((404, body)))
    assert code == doctor.EXIT_PROBLEMS  # the 404 itself
    assert f"No mailbox {MAILBOX} exists" in out
    assert "MISSING" not in out
    assert_never_not_granted(out)
    assert "UNSEEN Mail.ReadWrite" in out and "UNSEEN Mail.Send" in out and SPA_CHECK in out


def test_401_with_no_roles_points_at_its_own_fix():
    body = {"error": {"code": "InvalidAuthenticationToken",
                      "message": "The token contains no permissions, or permissions can not be understood."}}
    code, out, _ = run(parse(), token=graph_token([]), client=graph_client((401, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "see the next problem" not in out
    assert "follow 'To check' below; otherwise grant the permissions in Entra ID" in out
    assert "MISSING" not in out


def test_roles_claim_missing_entirely():
    token = make_jwt(tid=TID, aud="https://graph.microsoft.com", exp=int(time.time()) + 600)
    code, out, _ = run(parse(), token=token,
                       client=graph_client((403, {"error": {"code": "ErrorAccessDenied"}})))
    assert code == doctor.EXIT_PROBLEMS and "MISSING Mail.ReadWrite" in out


# --- probe errors --------------------------------------------------------------------------------


def test_403_from_rbac_scope_or_access_policy_with_roles_in_token():
    body = {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES), client=graph_client((403, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "although the token has Mail.ReadWrite, Mail.Send" in out
    assert "add up" in out and "Test-ApplicationAccessPolicy" in out
    assert "MISSING" not in out  # the roles themselves are fine


def test_403_from_application_access_policy():
    body = {"error": {"code": "ErrorAccessDenied", "message": "Access to OData is disabled: [RAOP] : "
                      "Blocked by tenant configured AppOnly AccessPolicy settings."}}
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES), client=graph_client((403, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "An Application Access Policy blocks the app" in out
    assert f"Test-ApplicationAccessPolicy -Identity {MAILBOX} -AppId {CLIENT}" in out
    assert "New-ManagementRoleAssignment" in out


@pytest.mark.parametrize(
    "code_,needle",
    [("ErrorInvalidUser", f"No mailbox {MAILBOX} exists"),
     ("MailboxNotEnabledForRESTAPI", "Exchange Online license"),
     ("SomethingElse", f"Graph found no mailbox {MAILBOX}")],
)
def test_404_mailbox_not_found_or_not_licensed(code_, needle):
    body = {"error": {"code": code_, "message": "nope"}}
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES), client=graph_client((404, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert needle in out and f"HTTP 404 {code_}" in out


def test_401_from_graph_after_one_refresh():
    token = graph_token(ALL_ROLES)
    body = {"error": {"code": "InvalidAuthenticationToken", "message": "Access token validation failure."}}
    seen = []
    code, out, _ = run(parse(), token=token, client=graph_client((401, body), seen=seen))
    assert code == doctor.EXIT_PROBLEMS
    assert len(seen) == 2  # the transport refreshed the token once
    assert FakeCredentials.instances[-1].calls[-1] == (True, token)
    assert "Microsoft Graph rejected the token (401)" in out and "clock" in out
    assert_clean(out, token)


def test_429_is_reported_not_waited_for():
    body = {"error": {"code": "ApplicationThrottled"}}
    client = httpx.Client(transport=httpx.MockTransport(
        lambda r: httpx.Response(429, json=body, headers={"Retry-After": "30"})))
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES), client=client)
    assert code == doctor.EXIT_PROBLEMS
    assert "throttling" in out and "30 s" in out


def test_500_is_reported():
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES),
                       client=graph_client((500, {"error": {"code": "InternalServerError"}})))
    assert code == doctor.EXIT_PROBLEMS and "internal error" in out


def test_network_error_on_probe():
    code, out, _ = run(parse(), token=graph_token(ALL_ROLES),
                       client=graph_client(httpx.ConnectError("no route to host")))
    assert code == doctor.EXIT_PROBLEMS
    assert "could not reach Microsoft Graph" in out and "HTTPS_PROXY" in out


# --- token errors --------------------------------------------------------------------------------


def test_authentication_error_stops_before_the_probe():
    exc = errors.AuthenticationError(
        f"Microsoft Entra ID refused a token for client_id {CLIENT!r}: invalid_client (AADSTS7000215). "
        "Fix: client_secret is wrong.",
        code="invalid_client", hint="client_secret is wrong. Pass the secret's *Value*.",
        aadsts=7000215, trace_id="trace-1", correlation_id="corr-1")
    seen = []
    code, out, _ = run(parse(), error=exc, client=graph_client(ok_inbox(), seen=seen))
    assert code == doctor.EXIT_PROBLEMS
    assert "FAILED Microsoft Entra ID refused a token" in out
    assert "Trace ID trace-1" in out and "Correlation ID corr-1" in out
    assert "Pass the secret's *Value*" in out
    assert "[2/3] Mailbox probe: skipped, no token" in out
    assert seen == []
    assert_clean(out)


def test_entra_unreachable():
    code, out, _ = run(parse(), error=errors.TransportError("Could not reach Microsoft Entra ID"))
    assert code == doctor.EXIT_PROBLEMS and "login.microsoftonline.com" in out


def test_token_that_is_not_a_jwt():
    code, out, _ = run(parse(), token="opaque-token-value", client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_PROBLEMS
    assert "not a JWT" in out and "UNKNOWN" in out
    assert "opaque-token-value" not in out


def test_token_for_another_audience():
    token = graph_token(ALL_ROLES, aud="https://outlook.office365.com")
    code, out, _ = run(parse(), token=token, client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_PROBLEMS and "not for Microsoft Graph" in out


# --- secrets never in the output -----------------------------------------------------------------


@pytest.mark.parametrize("via_flag", [True, False])
def test_secret_never_printed(via_flag):
    """Even when an error message would echo it, the secret is redacted."""
    exc = errors.AuthenticationError(f"refused (echo {SECRET})", code="invalid_client", hint=f"x {SECRET}")
    args = parse("--client-secret", SECRET) if via_flag else parse()
    env = {} if via_flag else {doctor.ENV_SECRET: SECRET}
    code, out, err = run(args, env=env, error=exc)
    assert code == doctor.EXIT_PROBLEMS
    assert_clean(out + err)
    assert "********" in out
    assert ("shell history" in out) is via_flag
    assert ("from --client-secret" if via_flag else f"from {doctor.ENV_SECRET}") in out


def run_raw(args, *, env, error=None, token=None, client=None):
    """(exit code, stdout + stderr exactly as written: not whitespace-normalised)."""
    out, err = io.StringIO(), io.StringIO()
    code = doctor.run(args, env=env, credentials_factory=factory(token or "", error), http_client=client,
                      out=out, err=err)
    return code, out.getvalue() + err.getvalue()


def assert_absent(raw, *secrets):
    """Not in the raw output, and not split across lines either (whitespace squeezed out)."""
    squeezed = "".join(raw.split())
    for secret in secrets:
        assert secret not in raw
        assert "".join(secret.split()) not in squeezed


def pem_lines(pem):
    return [ln for ln in pem.splitlines() if ln and not ln.startswith("-----") and len(ln) >= 16]


@pytest.mark.parametrize("width", [8, 20, 37, 64, 100, 250])
@pytest.mark.parametrize("mode", ["certificate", "client-secret"])
def test_pem_key_and_short_secret_never_printed_whatever_the_width(
    mode, width, monkeypatch, tmp_path, pem_material
):
    """P6: redaction runs on the complete text, before it is wrapped or split at its line breaks.

    The error text holds a multiline PEM private key three ways (as is, repr()-escaped, cut short)
    and short secrets, one with spaces that a narrow wrap would split."""
    monkeypatch.setattr(doctor, "_WIDTH", width)
    if mode == "certificate":
        path = tmp_path / "app.pem"
        path.write_text(pem_material["encrypted"] + pem_material["cert"])
        args, pem = parse("--certificate", str(path)), pem_material["encrypted"]
        short, spaced = "Pq7#z", "open sesame 42"
        env = {doctor.ENV_PASSPHRASE: short}
    else:  # the key in the error is not one doctor loaded: only the PEM pattern can catch it
        args, pem = parse(), pem_material["key"]
        short, spaced = "k9#Q", "open sesame 42"
        env = {doctor.ENV_SECRET: short, doctor.ENV_PASSPHRASE: spaced}
    if mode == "certificate":
        env[doctor.ENV_SECRET] = spaced  # set but unused: still never printed
    exc = errors.AuthenticationError(
        f"Microsoft Entra ID refused: could not use the key\n{pem}\nrepr {pem!r}\n"
        f"cut {pem[:200]}\nwith passphrase {short} or '{spaced}'.",
        code="invalid_client", hint=f"check {pem} and {short} ({spaced})")
    code, raw = run_raw(args, env=env, error=exc)
    assert code == doctor.EXIT_PROBLEMS
    assert_absent(raw, short, spaced, *pem_lines(pem))
    assert "-----BEGIN" not in raw and "PRIVATE KEY-----" not in raw
    assert "private-key-redacted>" in raw and "********" in raw


def test_secret_cut_by_the_300_character_limit_is_still_redacted():
    """A raw error body is redacted before it is cut: a cut leaves a prefix the secret no longer matches."""
    body = "x" * 280 + SECRET + " tail"

    def handler(request):
        return httpx.Response(500, text=body, headers={"content-type": "text/plain"})

    client = httpx.Client(transport=httpx.MockTransport(handler))
    code, raw = run_raw(parse(), env={doctor.ENV_SECRET: SECRET}, token=graph_token(ALL_ROLES),
                        client=client)
    assert code == doctor.EXIT_PROBLEMS and "HTTP 500" in raw
    assert SECRET[:12] not in raw


def test_other_tokens_and_credential_fields_are_redacted():
    """Not only the token doctor got: any JWT, bearer value or credential field an error echoes."""
    other_jwt = make_jwt(sub="someone-else", aud="api://x")
    exc = errors.AuthenticationError(
        f"refused: client_assertion={other_jwt}&grant_type=client_credentials; "
        "Authorization: Bearer abcdefghijklmnopqrstuvwxyz0123; "
        '{"client_secret": "not-the-configured-one", "password": "hunter2hunter2"}',
        code="invalid_client")
    code, raw = run_raw(parse(), env={doctor.ENV_SECRET: SECRET}, error=exc)
    assert code == doctor.EXIT_PROBLEMS
    assert_absent(raw, other_jwt, "abcdefghijklmnopqrstuvwxyz0123", "not-the-configured-one",
                  "hunter2hunter2")
    assert "grant_type=client_credentials" in raw  # what is not a secret stays readable


def test_redact_unit_cases():
    body = "\n".join(["QUJD" * 16] * 3) + "\nQUI="
    pem = f"-----BEGIN PRIVATE KEY-----\n{body}\n-----END PRIVATE KEY-----\n"
    assert doctor.redact(f"a {pem} b", []) == "a <private-key-redacted>\n b"
    assert doctor.redact(f"a {pem!r} b", []) == "a '<private-key-redacted>\\n' b"
    # cut short: the base64 goes, the prose after it stays
    assert doctor.redact(f"cut {pem[:120]} and the rest.", []) == "cut <private-key-redacted> and the rest."
    # a bare marker, as in doctor's own hint about the PEM format, is kept
    hint = "exactly one PEM private key ('-----BEGIN PRIVATE KEY-----'), ideally"
    assert doctor.redact(hint, []) == hint
    # a PEM key doctor loaded is also caught without its markers, its lines joined or one by one
    lines = pem_lines(pem)
    assert doctor.MASK in doctor.redact("".join(lines), [pem])
    assert lines[0] not in doctor.redact(f"line {lines[0]}", [pem])
    # escaped forms of a known secret
    assert doctor.redact('{"p": "a\\"b c"} a%22b+c a%22b%20c', ['a"b c']).count(doctor.MASK) == 3


# --- URL query strings (P3: ewsgraph._redaction.redact_url_queries) -------------------------------

LEAKY_URL = ("https://graph.microsoft.com/v1.0/users/user@contoso.com/messages?%24filter=from%2F"
             "emailAddress%2Faddress%20eq%20%27boss%40contoso.com%27&authtoken=AbCdEf123")


def test_url_query_in_a_graph_error_is_redacted():
    body = {"error": {"code": "BadRequest", "message": f"Invalid request {LEAKY_URL}"}}
    code, raw = run_raw(parse(), env={doctor.ENV_SECRET: SECRET}, token=graph_token(ALL_ROLES),
                        client=graph_client((400, body)))
    assert code == doctor.EXIT_PROBLEMS
    assert "boss%40contoso.com" not in raw and "authtoken" not in raw
    assert "https://graph.microsoft.com/v1.0/users/user@contoso.com/messages?<redacted>" in raw


def test_url_query_in_an_entra_error_is_redacted():
    exc = errors.TransportError(
        "POST https://login.microsoftonline.com/x/oauth2/v2.0/token?client_info=1&secret_hint=AbCdEf123 "
        "failed")
    code, raw = run_raw(parse(), env={doctor.ENV_SECRET: SECRET}, error=exc)
    assert code == doctor.EXIT_PROBLEMS
    assert "AbCdEf123" not in raw and "client_info" not in raw
    assert "oauth2/v2.0/token?<redacted>" in raw


def test_flag_secret_wins_over_env():
    run(parse("--client-secret", "flag-secret-value"), env={doctor.ENV_SECRET: SECRET},
        token=graph_token(ALL_ROLES), client=graph_client(ok_inbox()))
    assert FakeCredentials.instances[-1].client_secret == "flag-secret-value"


# --- certificate ---------------------------------------------------------------------------------


@pytest.fixture(scope="module")
def pem_material():
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID

    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "ewsgraph-doctor-test")])
    now = dt.datetime.now(dt.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key())
            .serial_number(x509.random_serial_number()).not_valid_before(now - dt.timedelta(days=1))
            .not_valid_after(now + dt.timedelta(days=30)).sign(key, hashes.SHA256()))
    key_pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                serialization.NoEncryption()).decode()
    encrypted_pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                      serialization.BestAvailableEncryption(b"pass-phrase-1")).decode()
    cert_pem = cert.public_bytes(serialization.Encoding.PEM).decode()
    return {"key": key_pem, "encrypted": encrypted_pem, "cert": cert_pem,
            "thumbprint": cert.fingerprint(hashes.SHA1()).hex().upper()}


def test_certificate_with_key_and_cert(tmp_path, pem_material):
    path = tmp_path / "app.pem"
    path.write_text(pem_material["key"] + pem_material["cert"])
    code, out, _ = run(parse("--certificate", str(path)), env={doctor.ENV_SECRET: SECRET},
                       token=graph_token(ALL_ROLES), client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_OK
    certificate = FakeCredentials.instances[-1].certificate
    assert certificate == {"private_key": pem_material["key"].strip(),
                           "public_certificate": pem_material["cert"].strip()}
    assert FakeCredentials.instances[-1].client_secret is None
    assert f"certificate from {path}" in out and "is set but not used" in out
    assert "PRIVATE KEY" not in out


def test_certificate_accepted_by_real_credentials(tmp_path, pem_material):
    """The dict doctor builds passes ewsgraph.auth's validation (encrypted key + thumbprint)."""
    path = tmp_path / "key.pem"
    path.write_text(pem_material["encrypted"])
    captured = {}

    def real(*args, **kwargs):
        captured["credentials"] = doctor_default_factory()(*args, **kwargs)
        return FakeCredentials(*args, token=graph_token(ALL_ROLES), **kwargs)

    env = {doctor.ENV_PASSPHRASE: "pass-phrase-1"}
    code, out, _ = run(parse("--certificate", str(path), "--thumbprint", pem_material["thumbprint"]),
                       env=env, credentials_factory=real, client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_OK, out
    assert captured["credentials"].certificate["thumbprint"] == pem_material["thumbprint"]
    assert "pass-phrase-1" not in out


def test_certificate_without_thumbprint_or_cert_is_a_usage_error(tmp_path, pem_material):
    path = tmp_path / "key.pem"
    path.write_text(pem_material["key"])
    code, _, err = run(parse("--certificate", str(path)), credentials_factory=doctor_default_factory())
    assert code == doctor.EXIT_USAGE and "thumbprint" in err


@pytest.mark.parametrize(
    "content,needle",
    [(b"\x30\x82\x01\x02binary pfx", "not a PEM text file"),
     (b"-----BEGIN CERTIFICATE-----\nAAAA\n-----END CERTIFICATE-----\n", "has no private key"),
     (None, "cannot read --certificate")],
)
def test_unusable_certificate_files(tmp_path, content, needle):
    path = tmp_path / "x.pem"
    if content is not None:
        path.write_bytes(content)
    code, out, err = run(parse("--certificate", str(path)))
    assert code == doctor.EXIT_USAGE and needle in err and out == ""
    if content is not None and needle != "has no private key":
        assert "openssl pkcs12" in err


# --- end to end with the real OAuth2Credentials (MSAL replaced) ----------------------------------


class _FakeMsalApp:
    result: dict = {}

    def __init__(self, client_id, client_credential=None, authority=None, **kwargs):
        self.client_credential = client_credential

    def acquire_token_for_client(self, scopes, **kwargs):
        return dict(self.result)

    def remove_tokens_for_client(self):
        pass


def test_real_credentials_entra_refuses(monkeypatch):
    _FakeMsalApp.result = {
        "error": "invalid_client",
        "error_description": "AADSTS7000215: Invalid client secret provided. Trace ID: t "
                             "Correlation ID: c Timestamp: 2026-11-08 10:00:00Z",
        "error_codes": [7000215], "trace_id": "trace-9", "correlation_id": "corr-9",
    }
    monkeypatch.setattr(msal, "ConfidentialClientApplication", _FakeMsalApp)
    code, out, err = run(parse(), credentials_factory=doctor_default_factory())
    assert code == doctor.EXIT_PROBLEMS
    assert "AADSTS7000215" in out and "Value" in out and "trace-9" in out
    assert_clean(out + err)


def test_real_credentials_all_good(monkeypatch):
    token = graph_token(ALL_ROLES)
    _FakeMsalApp.result = {"access_token": token, "token_type": "Bearer", "expires_in": 3599,
                           "token_source": "identity_provider"}
    monkeypatch.setattr(msal, "ConfidentialClientApplication", _FakeMsalApp)
    seen = []
    code, out, err = run(parse(), credentials_factory=doctor_default_factory(),
                         client=graph_client(ok_inbox(), seen=seen))
    assert code == doctor.EXIT_OK, out
    assert seen[0].headers["Authorization"] == f"Bearer {token}"
    assert_clean(out + err, token)


def test_token_without_expiry_claim():
    token = make_jwt(roles=ALL_ROLES, tid=TID, aud="00000003-0000-0000-c000-000000000000")
    code, out, _ = run(parse(), token=token, client=graph_client(ok_inbox()))
    assert code == doctor.EXIT_OK and "expires unknown" in out


# --- exit codes: 0 ready, 1 problems found, 2 usage error, 3 could not verify ----------------------
# A run with no problem but items "To check" (e.g. roles that may come from RBAC for Applications) is
# not "ready": it exits 3. Problems win over checks: both together exit 1.

RESULT_LINE = re.compile(r"^Result: (?P<verdict>[a-z ]+) \(exit code (?P<code>\d)\)\. ", re.MULTILINE)
READ_403 = (403, {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}})
GRAPH_500 = (500, {"error": {"code": "InternalServerError"}})
NOTHING_LEFT = "No problem found and nothing left to check."


@pytest.mark.parametrize(
    "token,probe,expected,detail,has_problem,has_check",
    [
        (graph_token(ALL_ROLES), ok_inbox(), doctor.EXIT_OK, NOTHING_LEFT, False, False),
        # only the optional Calendars.ReadWrite is absent: a WARN, not a check
        (graph_token(["Mail.ReadWrite", "Mail.Send"]), ok_inbox(), doctor.EXIT_OK, NOTHING_LEFT, False,
         False),
        # Mail.Send may come from RBAC for Applications: no problem, but not verified either
        (graph_token(["Mail.ReadWrite"]), ok_inbox(), doctor.EXIT_UNVERIFIED,
         "No problem found, but 1 thing could not be checked from here: see 'To check' below.", False,
         True),
        (graph_token([]), ok_inbox(), doctor.EXIT_UNVERIFIED, "but 1 thing could not be checked", False,
         True),
        (graph_token(["Mail.Send"]), READ_403, doctor.EXIT_PROBLEMS, "1 problem, with its fix below.", True,
         False),
        # mixed: a problem and an item to check -> 1
        (graph_token([]), READ_403, doctor.EXIT_PROBLEMS,
         "1 problem, with its fix below; also 1 thing to check.", True, True),
        (graph_token(["Mail.ReadWrite"]), GRAPH_500, doctor.EXIT_PROBLEMS,
         "1 problem, with its fix below; also 1 thing to check.", True, True),
        (graph_token(ALL_ROLES, aud="https://outlook.office365.com"), GRAPH_500, doctor.EXIT_PROBLEMS,
         "2 problems, each with its fix below.", True, False),
    ],
    ids=["ready", "optional-warning-only", "to-check-only", "no-roles-to-check-only", "problem-only",
         "mixed-403", "mixed-500", "two-problems"],
)
def test_exit_code_and_summary_line(token, probe, expected, detail, has_problem, has_check):
    code, raw = run_raw(parse(), env={doctor.ENV_SECRET: SECRET}, token=token, client=graph_client(probe))
    assert code == expected
    # one summary line, verdict and code together on its first line, matching the exit code
    (match,) = RESULT_LINE.finditer(raw)
    assert match["verdict"] == doctor.VERDICTS[expected] and match["code"] == str(expected)
    text = flat(raw)
    assert detail in text
    assert ("Problem 1:" in text) is has_problem and ("To check 1:" in text) is has_check


def test_exit_code_values_are_fixed():
    """Scripts depend on the numbers; each has its own verdict word."""
    assert (doctor.EXIT_OK, doctor.EXIT_PROBLEMS, doctor.EXIT_USAGE, doctor.EXIT_UNVERIFIED) == (0, 1, 2, 3)
    assert doctor.VERDICTS == {0: "ready", 1: "problems found", 2: "usage error", 3: "could not verify"}
    code, out, err = run(parse(), env={})
    assert code == 2 and out == "" and "Result:" not in err


def test_help_explains_every_exit_code(capsys):
    with pytest.raises(SystemExit) as info:
        main(["doctor", "--help"])
    assert info.value.code == 0
    text = flat(capsys.readouterr().out)
    assert "exit codes: 0 ready: no problem found and nothing left to check" in text
    assert "1 problems found: each one is printed with its fix (items \"To check\" may be listed too)" in text
    assert " 2 usage error " in text
    assert ("3 could not verify: no problem found, but items \"To check\" remain: permissions that "
            "tokens cannot show (RBAC for Applications)") in text
    assert "Result: could not verify (exit code 3)." in text  # how the summary line shows it


def test_console_entry_returns_3_when_only_checks_remain(monkeypatch, capsys):
    """Through cli.main (the console script, which sys.exit()s its value) with the real
    OAuth2Credentials: a script sees 3, not 0, when Mail.Send is not in the token."""
    _FakeMsalApp.result = {"access_token": graph_token(["Mail.ReadWrite"]), "token_type": "Bearer",
                           "expires_in": 3599}
    monkeypatch.setattr(msal, "ConfidentialClientApplication", _FakeMsalApp)
    seen = []

    def handler(request):
        seen.append(request)
        return httpx.Response(200, json={"id": "inbox-id", "totalItemCount": 1})

    real_client = httpx.Client  # HttpTransport builds its own client when none is injected
    monkeypatch.setattr(httpx, "Client",
                        lambda **kw: real_client(transport=httpx.MockTransport(handler), **kw))
    monkeypatch.setenv(doctor.ENV_SECRET, SECRET)
    monkeypatch.delenv(doctor.ENV_PASSPHRASE, raising=False)
    code = main(["doctor", "--tenant-id", TENANT, "--client-id", CLIENT, "--mailbox", MAILBOX])
    out = flat(capsys.readouterr().out)
    assert code == doctor.EXIT_UNVERIFIED == 3, out
    assert len(seen) == 1 and "Result: could not verify (exit code 3)." in out
