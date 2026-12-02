"""Offline tests for tools/tenant (stream T1): check_env.py, and static checks of the PowerShell scripts.

Run: .venv/bin/pytest tools/tenant
Nothing here touches the network or a tenant. The PowerShell scripts cannot run offline; they get a
lexical check here (brackets, strings, variable names PowerShell would misread) and, where pwsh is
installed (GitHub's ubuntu runners have it), a real parse with PowerShell's own parser.
"""

from __future__ import annotations

import datetime as dt
import importlib.util
import io
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
LIVE_PY = ROOT / "src" / "ewsgraph" / "testing" / "live.py"
SCRIPTS = sorted(HERE.glob("*.ps1"))


def _load_check_env():
    spec = importlib.util.spec_from_file_location("tools_tenant_check_env", HERE / "check_env.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module  # dataclasses look the module up while the class is built
    spec.loader.exec_module(module)
    return module


check_env = _load_check_env()

SECRET = "Xy8Q~s3cr3t.Value_ABCDEFGHIJKLmnopqrstuvwx"
NOSEND_SECRET = "Ab8Q~other.Secret_ZYXWVUTSRQPONmlkjihgfed"
GOOD = {
    "EWSGRAPH_LIVE": "1",
    "EWSGRAPH_TENANT_ID": "11111111-2222-3333-4444-555555555555",
    "EWSGRAPH_CLIENT_ID": "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    "EWSGRAPH_CLIENT_SECRET": SECRET,
    "EWSGRAPH_MAILBOX": "admin@contoso.onmicrosoft.com",
    "EWSGRAPH_NOSEND_CLIENT_ID": "ffffffff-0000-1111-2222-333333333333",
    "EWSGRAPH_NOSEND_CLIENT_SECRET": NOSEND_SECRET,
    "EWSGRAPH_EWS_ENABLED": "1",
}
NOW = dt.datetime(2026, 11, 9, 12, 0, tzinfo=dt.timezone.utc)


@pytest.fixture(autouse=True)
def _no_live_environment(monkeypatch):
    for key in list(os.environ):
        if key.startswith("EWSGRAPH_"):
            monkeypatch.delenv(key)


def write_env(tmp_path, values=None, *, extra="", quote="'"):
    values = GOOD if values is None else values
    lines = [f"{key}={quote}{value}{quote}" if value else f"{key}=" for key, value in values.items()]
    path = tmp_path / ".env.live"
    path.write_text("# test file\n" + "\n".join(lines) + "\n" + extra, encoding="utf-8")
    path.chmod(0o600)
    return path


def run(*argv, runner=None, now=NOW):
    out = io.StringIO()
    code = check_env.main([str(a) for a in argv], out=out, runner=runner, now=now)
    return code, out.getvalue()


# --- check_env.py ---------------------------------------------------------------------------------------


def test_complete_file_is_ready_and_secrets_stay_hidden(tmp_path):
    code, text = run(write_env(tmp_path))
    assert code == check_env.EXIT_READY, text
    assert "Result: ready" in text
    assert SECRET not in text and NOSEND_SECRET not in text
    assert "set (hidden)" in text and "admin@contoso.onmicrosoft.com" in text
    assert re.search(r"no-send permission test\s+on", text)
    assert re.search(r"exchangelib comparison \(EWS\)\s+on", text)
    assert re.search(r"out-of-scope \(RBAC\) 403 test\s+off", text)


def test_every_missing_required_value_is_named(tmp_path):
    code, text = run(write_env(tmp_path, {"EWSGRAPH_LIVE": "1"}))
    assert code == check_env.EXIT_PROBLEMS
    for name in ("EWSGRAPH_TENANT_ID", "EWSGRAPH_CLIENT_ID", "EWSGRAPH_MAILBOX", "EWSGRAPH_CLIENT_SECRET"):
        assert name in text
    assert "Result: not ready" in text


def test_live_flag_must_be_one(tmp_path):
    code, text = run(write_env(tmp_path, {**GOOD, "EWSGRAPH_LIVE": "0"}))
    assert code == check_env.EXIT_PROBLEMS and "EWSGRAPH_LIVE must be 1" in text


def test_missing_file(tmp_path):
    code, text = run(tmp_path / "nope.env")
    assert code == check_env.EXIT_PROBLEMS and "does not exist" in text and "setup.ps1" in text


def test_secret_id_instead_of_value(tmp_path):
    secret_id = "12345678-1234-1234-1234-123456789abc"
    code, text = run(write_env(tmp_path, {**GOOD, "EWSGRAPH_CLIENT_SECRET": secret_id}))
    assert code == check_env.EXIT_PROBLEMS and "secret's Value" in text
    assert secret_id not in text


def test_malformed_ids_and_addresses(tmp_path):
    values = {**GOOD, "EWSGRAPH_CLIENT_ID": "ewsgraph-test", "EWSGRAPH_TENANT_ID": "not a tenant",
              "EWSGRAPH_MAILBOX": "admin", "EWSGRAPH_OUT_OF_SCOPE_MAILBOX": "outside@"}
    code, text = run(write_env(tmp_path, values))
    assert code == check_env.EXIT_PROBLEMS
    for fragment in ("EWSGRAPH_CLIENT_ID is not a GUID", "EWSGRAPH_TENANT_ID is neither",
                     "EWSGRAPH_MAILBOX 'admin' is not", "EWSGRAPH_OUT_OF_SCOPE_MAILBOX 'outside@' is not"):
        assert fragment in text


def test_tenant_domain_is_accepted(tmp_path):
    code, text = run(write_env(tmp_path, {**GOOD, "EWSGRAPH_TENANT_ID": "contoso.onmicrosoft.com"}))
    assert code == check_env.EXIT_READY, text


def test_out_of_scope_mailbox_must_differ(tmp_path):
    values = {**GOOD, "EWSGRAPH_OUT_OF_SCOPE_MAILBOX": "ADMIN@contoso.onmicrosoft.com"}
    code, text = run(write_env(tmp_path, values))
    assert code == check_env.EXIT_PROBLEMS and "cannot reach" in text


def test_nosend_app_checks(tmp_path):
    same = {**GOOD, "EWSGRAPH_NOSEND_CLIENT_ID": GOOD["EWSGRAPH_CLIENT_ID"]}
    code, text = run(write_env(tmp_path, same))
    assert code == check_env.EXIT_PROBLEMS and "must be ewsgraph-test-nosend" in text

    half = {k: v for k, v in GOOD.items() if k != "EWSGRAPH_NOSEND_CLIENT_SECRET"}
    code, text = run(write_env(tmp_path, half))
    assert code == check_env.EXIT_READY and "no-send test is skipped" in text
    assert re.search(r"no-send permission test\s+off", text)

    shared = {**GOOD, "EWSGRAPH_NOSEND_CLIENT_SECRET": SECRET}
    code, text = run(write_env(tmp_path, shared))
    assert code == check_env.EXIT_PROBLEMS and "same as EWSGRAPH_CLIENT_SECRET" in text and SECRET not in text


def test_mistakes_load_live_config_accepts_silently(tmp_path):
    extra = (
        f"export EWSGRAPH_MAILBOX_2=second@contoso.onmicrosoft.com\n"
        f"EWSGRAPH_EWS_ENABLED=1 # on\n"
        f"EWSGRAPH_CLIENT_SECRT={SECRET}\n"
        f"EWSGRAPH_CLIENT_SECRET={SECRET}\n"
        "just some words\n"
    )
    code, text = run(write_env(tmp_path, extra=extra))
    assert "remove 'export'" in text
    assert "inline comment" in text
    assert "EWSGRAPH_CLIENT_SECRT is not a variable" in text and "did you mean EWSGRAPH_CLIENT_SECRET" in text
    assert "EWSGRAPH_CLIENT_SECRET appears more than once" in text
    assert "has no '='" in text
    assert "EWSGRAPH_EWS_ENABLED should be 1 or 0" in text
    assert SECRET not in text


def test_secret_expiry_comments(tmp_path):
    expired = "# EWSGRAPH_CLIENT_SECRET expires 2026-11-01T00:00:00Z\n"
    code, text = run(write_env(tmp_path, extra=expired))
    assert code == check_env.EXIT_PROBLEMS and "expired on 2026-11-01" in text and "-RotateSecrets" in text

    soon = "# EWSGRAPH_NOSEND_CLIENT_SECRET expires 2026-11-11T00:00:00Z\n"
    code, text = run(write_env(tmp_path, extra=soon))
    assert code == check_env.EXIT_READY and "expires on 2026-11-11" in text

    later = "# EWSGRAPH_CLIENT_SECRET expires 2026-12-09T08:00:00Z\n"
    code, text = run(write_env(tmp_path, extra=later))
    assert code == check_env.EXIT_READY and "set (hidden), expires 2026-12-09T08:00:00Z" in text


@pytest.mark.skipif(os.name != "posix", reason="POSIX file modes")
def test_file_readable_by_others_is_warned(tmp_path):
    path = write_env(tmp_path)
    path.chmod(0o644)
    code, text = run(path)
    assert code == check_env.EXIT_READY and "chmod 600" in text


def test_environment_overrides_are_reported_without_values(tmp_path, monkeypatch):
    monkeypatch.setenv("EWSGRAPH_MAILBOX", "someone.else@contoso.onmicrosoft.com")
    code, text = run(write_env(tmp_path))
    assert code == check_env.EXIT_READY  # the file itself is fine
    assert "overriding the file" in text and "EWSGRAPH_MAILBOX" in text
    assert "someone.else" not in text
    assert os.environ["EWSGRAPH_MAILBOX"] == "someone.else@contoso.onmicrosoft.com"  # restored

    monkeypatch.setenv("EWSGRAPH_LIVE", "0")
    code, text = run(write_env(tmp_path))
    assert "would be skipped" in text


def test_parsing_matches_load_live_config(tmp_path):
    from ewsgraph.testing.live import load_live_config

    extra = 'EWSGRAPH_MAILBOX_2 = "second@contoso.onmicrosoft.com"\n'
    path = write_env(tmp_path, extra=extra, quote="")
    parsed = check_env.parse_env_file(path.read_text(encoding="utf-8")).values
    config = load_live_config(path)
    assert config.client_secret == parsed["EWSGRAPH_CLIENT_SECRET"] == SECRET
    assert config.mailbox_2 == parsed["EWSGRAPH_MAILBOX_2"] == "second@contoso.onmicrosoft.com"
    assert config.nosend_client_id == parsed["EWSGRAPH_NOSEND_CLIENT_ID"]
    assert config.ews_enabled


def test_doctor_gets_the_secret_through_the_environment_only(tmp_path):
    calls = []

    def runner(args, env):
        calls.append((list(args), dict(env)))
        return 3

    code, text = run(write_env(tmp_path), "--doctor", runner=runner)
    assert code == 3
    (args, env), = calls
    assert args[1:4] == ["-m", "ewsgraph.cli", "doctor"]
    assert args[args.index("--client-id") + 1] == GOOD["EWSGRAPH_CLIENT_ID"]
    assert args[args.index("--tenant-id") + 1] == GOOD["EWSGRAPH_TENANT_ID"]
    assert args[args.index("--mailbox") + 1] == GOOD["EWSGRAPH_MAILBOX"]
    assert SECRET not in " ".join(args) and env["EWSGRAPH_CLIENT_SECRET"] == SECRET
    assert SECRET not in text


def test_doctor_for_the_nosend_app(tmp_path):
    calls = []
    code, text = run(write_env(tmp_path), "--doctor", "--nosend",
                     runner=lambda args, env: calls.append((list(args), dict(env))) or 1)
    assert code == 1
    (args, env), = calls
    assert args[args.index("--client-id") + 1] == GOOD["EWSGRAPH_NOSEND_CLIENT_ID"]
    assert env["EWSGRAPH_CLIENT_SECRET"] == NOSEND_SECRET
    assert "Mail.Send is reported missing" in text and NOSEND_SECRET not in text


def test_doctor_is_not_run_when_the_file_is_not_ready(tmp_path):
    calls = []
    path = write_env(tmp_path, {"EWSGRAPH_LIVE": "1"})
    code, _ = run(path, "--doctor", runner=lambda args, env: calls.append(args) or 0)
    assert code == check_env.EXIT_PROBLEMS and calls == []


def test_usage_errors(tmp_path):
    with pytest.raises(SystemExit) as exc:
        run(write_env(tmp_path), "--nosend")
    assert exc.value.code == check_env.EXIT_USAGE


# --- contract with ewsgraph.testing.live and setup.ps1 ---------------------------------------------------


def _variables_read_by_live_py():
    names = set(re.findall(r'get\("(EWSGRAPH_[A-Z0-9_]+)"\)', LIVE_PY.read_text(encoding="utf-8")))
    assert "EWSGRAPH_LIVE" in names and "EWSGRAPH_MAILBOX" in names  # the regex still finds them
    return names


def test_check_env_knows_every_variable_of_live_py():
    assert _variables_read_by_live_py() <= set(check_env.VARIABLES)


def test_setup_writes_every_variable_of_live_py():
    setup = (HERE / "setup.ps1").read_text(encoding="utf-8")
    common = (HERE / "common.ps1").read_text(encoding="utf-8")
    for name in _variables_read_by_live_py():
        assert f"'{name}' =" in setup, f"setup.ps1 does not write {name}"
        assert f"'{name}'" in common, f"common.ps1 EnvKeys lacks {name}"


# --- PowerShell: static checks (pwsh is not needed) ------------------------------------------------------

_PAIRS = {")": "(", "]": "[", "}": "{"}
# "$name:" is read by PowerShell as a scope- or drive-qualified variable; only these prefixes are meant.
_SCOPES = {"script", "global", "local", "private", "using", "env", "function", "variable", "alias"}
_VARIABLE = re.compile(r"\$([A-Za-z_][A-Za-z0-9_]*)([:?])")


def scan_powershell(text: str) -> list[str]:
    """Problems a PowerShell parser would report, found lexically: unbalanced brackets, unterminated
    strings or block comments, here-strings (not handled here), "$name:" and "$name?" in code or in
    double-quoted strings ("$x: y" is a drive-qualified variable; "$x?" a variable named "x?")."""
    problems: list[str] = []
    n = len(text)

    def line(i: int) -> int:
        return text.count("\n", 0, i) + 1

    def variable(i: int) -> None:
        match = _VARIABLE.match(text, i)
        if match and not (match[2] == ":" and match[1].lower() in _SCOPES):
            name, sign = match[1], match[2]
            problems.append(f"line {line(i)}: ${name}{sign} is misread; write ${{{name}}}{sign}")

    def single(i: int) -> int:
        j = i + 1
        while True:
            k = text.find("'", j)
            if k < 0:
                problems.append(f"line {line(i)}: unterminated '...' string")
                return n
            if text.startswith("''", k):
                j = k + 2
                continue
            return k + 1

    def double(i: int) -> int:
        j = i + 1
        while j < n:
            c = text[j]
            if c == "`":
                j += 2
            elif c == '"':
                if text.startswith('""', j):
                    j += 2
                    continue
                return j + 1
            elif c == "$" and text.startswith("$(", j):
                j = code(j + 2, nested=True)
            else:
                if c == "$":
                    variable(j)
                j += 1
        problems.append(f'line {line(i)}: unterminated "..." string')
        return n

    def code(i: int, nested: bool) -> int:
        stack: list[tuple[str, int]] = []
        while i < n:
            c = text[i]
            if c == "`":
                i += 2
                continue
            if text.startswith("<#", i):
                end = text.find("#>", i + 2)
                if end < 0:
                    problems.append(f"line {line(i)}: unterminated <# block comment")
                    return n
                i = end + 2
                continue
            if c == "#":
                end = text.find("\n", i)
                i = n if end < 0 else end
                continue
            if c == "@" and text[i + 1:i + 2] in ("'", '"') and text[i + 2:i + 3] in ("\n", "\r"):
                problems.append(f"line {line(i)}: here-string (this check does not handle them)")
            if c == "'":
                i = single(i)
                continue
            if c == '"':
                i = double(i)
                continue
            if c == "$":
                variable(i)
            if c in "([{":
                stack.append((c, i))
            elif c in ")]}":
                if not stack:
                    if nested and c == ")":
                        return i + 1
                    problems.append(f"line {line(i)}: unmatched {c}")
                else:
                    opener, at = stack.pop()
                    if _PAIRS[c] != opener:
                        problems.append(f"line {line(i)}: {c} closes {opener} from line {line(at)}")
            i += 1
        for opener, at in stack:
            problems.append(f"line {line(at)}: {opener} is never closed")
        if nested:
            problems.append("a $( subexpression is never closed")
        return n

    code(0, nested=False)
    return problems


def test_scanner_finds_typical_mistakes():
    assert scan_powershell("if ($a) { $b = @{ x = 1 } }\n") == []
    assert scan_powershell('Write-Host "a $($x -join ", ") b"; $s = \'it\'\'s\'') == []
    assert scan_powershell('Write-Host "$script:Name ${id}: ok $env:HOME"') == []
    assert any("never closed" in p for p in scan_powershell("function f { if ($a) { }\n"))
    assert any("unterminated" in p for p in scan_powershell("$a = 'oops\n"))
    assert any("misread" in p for p in scan_powershell('Write-Host "$id: failed"'))
    assert any("misread" in p for p in scan_powershell('$u = "$uri?x=1"'))
    assert any("closes" in p for p in scan_powershell("$a = @(1, 2}"))


@pytest.mark.parametrize("script", SCRIPTS, ids=lambda p: p.name)
def test_powershell_lexically_sound(script):
    assert scan_powershell(script.read_text(encoding="utf-8")) == []


@pytest.mark.parametrize("script", SCRIPTS, ids=lambda p: p.name)
def test_powershell_never_prints_a_secret_variable(script):
    text = script.read_text(encoding="utf-8")
    for number, line in enumerate(text.splitlines(), 1):
        if re.search(r"Write-(Host|Output|Note|Step|Warn|Verbose|Information|Warning)\b", line):
            secret = re.search(r"\.(Secret|secretText)\b|\$\w*[Ss]ecret\b(?!\.End)", line)
            assert not secret, f"{script.name}:{number}"


def test_scripts_exist_and_require_powershell_7():
    names = {p.name for p in SCRIPTS}
    assert {"setup.ps1", "teardown.ps1", "exchange.ps1", "common.ps1"} <= names
    for name in ("setup.ps1", "teardown.ps1", "exchange.ps1"):
        assert (HERE / name).read_text(encoding="utf-8").startswith("#Requires -Version 7")


@pytest.mark.skipif(shutil.which("pwsh") is None, reason="pwsh is not installed (ubuntu CI runners have it)")
@pytest.mark.parametrize("script", SCRIPTS, ids=lambda p: p.name)
def test_powershell_parses(script):
    path = str(script).replace("'", "''")
    command = (
        "$tokens = $null; $errors = $null; "
        "[System.Management.Automation.Language.Parser]::ParseFile("
        f"'{path}', [ref]$tokens, [ref]$errors) | Out-Null; "
        "foreach ($e in $errors) { Write-Output ('line ' + $e.Extent.StartLineNumber + ': ' + $e.Message) }; "
        "exit $errors.Count"
    )
    result = subprocess.run(["pwsh", "-NoProfile", "-NonInteractive", "-Command", command],
                            capture_output=True, text=True, timeout=120, check=False)
    assert result.returncode == 0, result.stdout + result.stderr
