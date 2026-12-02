"""Check a .env.live file for ewsgraph's live runs (wave 3, stream T1).

    .venv/bin/python tools/tenant/check_env.py [PATH] [--doctor [--nosend]]

PATH defaults to the file ``ewsgraph.testing.live`` reads (``.env.live`` in the project root), which
tools/tenant/setup.ps1 writes. The verdict is ``load_live_config``'s: the file is ready when it returns a
configuration from the file alone (EWSGRAPH_* environment variables are hidden for that check, then
reported separately because they override the file). On top of that the check names each missing or
malformed value, says which optional live tests are on, and catches mistakes the loader accepts
silently: a secret's ID pasted instead of its Value, ``export`` prefixes, inline comments, duplicate or
misspelt variable names, an expired secret, a file other users can read.

Secret values are never printed, not even in part.

``--doctor`` then runs ``ewsgraph doctor`` for the main app (``--nosend``: for the app without Mail.Send),
with the secret in the child's environment, never on its command line.

Exit codes: 0 ready, 1 problems found, 2 usage error; with --doctor, the doctor's exit code.
"""

from __future__ import annotations

import argparse
import datetime as dt
import difflib
import os
import re
import stat
import subprocess
import sys
from collections.abc import Callable, Iterator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import TextIO

from ewsgraph.testing.live import ENV_FILE, LiveConfig, load_live_config

PREFIX = "EWSGRAPH_"

# Every variable of ewsgraph.testing.live (plus doctor's passphrase), with what it is for.
VARIABLES: dict[str, str] = {
    "EWSGRAPH_LIVE": "required: 1 enables live runs",
    "EWSGRAPH_TENANT_ID": "required: Directory (tenant) ID",
    "EWSGRAPH_CLIENT_ID": "required: Application (client) ID of ewsgraph-test",
    "EWSGRAPH_CLIENT_SECRET": "required unless a certificate is used",
    "EWSGRAPH_CERTIFICATE_PATH": "optional: PEM with the private key, instead of the secret",
    "EWSGRAPH_CERTIFICATE_THUMBPRINT": "optional: SHA-1 thumbprint for the certificate",
    "EWSGRAPH_CERTIFICATE_PASSPHRASE": "optional: passphrase of an encrypted key (doctor)",
    "EWSGRAPH_MAILBOX": "required: the licensed test mailbox",
    "EWSGRAPH_MAILBOX_2": "optional: a second mailbox",
    "EWSGRAPH_OUT_OF_SCOPE_MAILBOX": "optional: mailbox the app must not reach (403 test)",
    "EWSGRAPH_NOSEND_CLIENT_ID": "optional: client ID of ewsgraph-test-nosend",
    "EWSGRAPH_NOSEND_CLIENT_SECRET": "optional: its secret",
    "EWSGRAPH_DELEGATED_CLIENT_ID": "optional: client ID of ewsgraph-test-delegated",
    "EWSGRAPH_DELEGATED_CLIENT_SECRET": "optional: its secret",
    "EWSGRAPH_EWS_ENABLED": "optional: 1 when EWS is allowed (exchangelib comparison)",
}
SECRETS = frozenset(
    {"EWSGRAPH_CLIENT_SECRET", "EWSGRAPH_NOSEND_CLIENT_SECRET", "EWSGRAPH_DELEGATED_CLIENT_SECRET",
     "EWSGRAPH_CERTIFICATE_PASSPHRASE"}
)

GUID = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")
ADDRESS = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+")
DOMAIN = re.compile(r"(?=.{1,253}$)(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,63}")
THUMBPRINT = re.compile(r"[0-9a-fA-F]{40}")
# setup.ps1 writes "# EWSGRAPH_CLIENT_SECRET expires 2026-12-09T08:00:00Z" above each secret.
EXPIRY = re.compile(r"#\s*(EWSGRAPH_[A-Z0-9_]+)\s+expires\s+(\S+)")
EXPIRY_WARNING = dt.timedelta(days=3)

EXIT_READY = 0
EXIT_PROBLEMS = 1
EXIT_USAGE = 2


@dataclass
class EnvFile:
    values: dict[str, str] = field(default_factory=dict)  # as load_live_config reads them: last one wins
    lines: dict[str, list[int]] = field(default_factory=dict)
    expiries: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


@dataclass
class Report:
    problems: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    config: LiveConfig | None = None

    @property
    def ready(self) -> bool:
        return self.config is not None and not self.problems


def parse_env_file(text: str) -> EnvFile:
    """Read KEY=VALUE lines the way ewsgraph.testing.live does, and note what it would get wrong."""
    env = EnvFile()
    for number, raw in enumerate(text.splitlines(), 1):
        line = raw.strip()
        if not line:
            continue
        if line.startswith("#"):
            match = EXPIRY.fullmatch(line)
            if match:
                env.expiries[match[1]] = match[2]
            continue
        if "=" not in line:
            env.warnings.append(f"line {number} has no '=' and is ignored")
            continue
        key, _, raw_value = line.partition("=")
        key, raw_value = key.strip(), raw_value.strip()
        if key.startswith("export "):
            name = key[len("export "):].strip()
            env.warnings.append(
                f"line {number}: 'export {name}=...' is read as a variable called 'export {name}', "
                f"not {name}: remove 'export'"
            )
        if raw_value[:1] not in ("'", '"') and " #" in raw_value:
            env.warnings.append(
                f"line {number}: {key} has an inline comment; it becomes part of the value: "
                "put comments on their own line"
            )
        if key in env.values:
            first = env.lines[key][0]
            env.warnings.append(f"{key} appears more than once (lines {first} and {number}); the last wins")
        env.values[key] = raw_value.strip('"').strip("'")
        env.lines.setdefault(key, []).append(number)
    return env


@contextmanager
def _without_live_environment() -> Iterator[None]:
    """load_live_config prefers environment variables over the file; hide them to judge the file alone."""
    saved = {key: os.environ.pop(key) for key in list(os.environ) if key.startswith(PREFIX)}
    try:
        yield
    finally:
        os.environ.update(saved)


def _parse_time(text: str) -> dt.datetime | None:
    try:
        value = dt.datetime.fromisoformat(text.replace("Z", "+00:00"))  # Python 3.10 has no "Z"
    except ValueError:
        return None
    return value if value.tzinfo else value.replace(tzinfo=dt.timezone.utc)


def check(path: Path, *, now: dt.datetime | None = None) -> Report:
    report = Report()
    now = now or dt.datetime.now(dt.timezone.utc)
    try:
        text = path.read_text(encoding="utf-8")
    except FileNotFoundError:
        report.problems.append(f"{path} does not exist: run tools/tenant/setup.ps1 (docs/TENANT_SETUP.md)")
        return report
    except (OSError, UnicodeDecodeError) as exc:
        report.problems.append(f"{path} cannot be read: {type(exc).__name__}")
        return report

    env = parse_env_file(text)
    report.warnings.extend(env.warnings)
    values = env.values

    def get(name: str) -> str:
        return values.get(name, "")

    problem, warn = report.problems.append, report.warnings.append

    if get("EWSGRAPH_LIVE") != "1":
        shown = repr(get("EWSGRAPH_LIVE")) if "EWSGRAPH_LIVE" in values else "not set"
        problem(f"EWSGRAPH_LIVE must be 1 (it is {shown}); otherwise live runs are off")

    tenant = get("EWSGRAPH_TENANT_ID")
    if not tenant:
        problem("EWSGRAPH_TENANT_ID is missing: the Directory (tenant) ID")
    elif not (GUID.fullmatch(tenant) or DOMAIN.fullmatch(tenant)):
        problem("EWSGRAPH_TENANT_ID is neither a GUID nor a domain")

    client = get("EWSGRAPH_CLIENT_ID")
    if not client:
        problem("EWSGRAPH_CLIENT_ID is missing: the Application (client) ID of ewsgraph-test")
    elif not GUID.fullmatch(client):
        problem("EWSGRAPH_CLIENT_ID is not a GUID: copy the Application (client) ID, not the name or object")

    secret, certificate = get("EWSGRAPH_CLIENT_SECRET"), get("EWSGRAPH_CERTIFICATE_PATH")
    if not (secret or certificate):
        problem("neither EWSGRAPH_CLIENT_SECRET nor EWSGRAPH_CERTIFICATE_PATH is set: no credential")
    if secret and GUID.fullmatch(secret):
        problem("EWSGRAPH_CLIENT_SECRET looks like the secret's ID (a GUID): it must be the secret's Value")
    if secret and certificate:
        warn("both EWSGRAPH_CLIENT_SECRET and EWSGRAPH_CERTIFICATE_PATH are set; live runs use the secret")
    if certificate and not Path(certificate).is_file():
        problem(f"EWSGRAPH_CERTIFICATE_PATH {certificate!r} is not a file (a relative path counts from here)")
    thumbprint = get("EWSGRAPH_CERTIFICATE_THUMBPRINT")
    if thumbprint and not THUMBPRINT.fullmatch(thumbprint.replace(":", "")):
        warn("EWSGRAPH_CERTIFICATE_THUMBPRINT is not 40 hex digits (SHA-1)")

    mailbox, mailbox_2 = get("EWSGRAPH_MAILBOX"), get("EWSGRAPH_MAILBOX_2")
    outside = get("EWSGRAPH_OUT_OF_SCOPE_MAILBOX")
    if not mailbox:
        problem("EWSGRAPH_MAILBOX is missing: the licensed test mailbox")
    for name, value in (("EWSGRAPH_MAILBOX", mailbox), ("EWSGRAPH_MAILBOX_2", mailbox_2),
                        ("EWSGRAPH_OUT_OF_SCOPE_MAILBOX", outside)):
        if value and not ADDRESS.fullmatch(value):
            problem(f"{name} {value!r} is not an e-mail address")
    if mailbox_2 and mailbox_2.lower() == mailbox.lower():
        warn("EWSGRAPH_MAILBOX_2 is the same as EWSGRAPH_MAILBOX")
    if outside and outside.lower() in {mailbox.lower(), mailbox_2.lower()}:
        problem("EWSGRAPH_OUT_OF_SCOPE_MAILBOX must be a mailbox the app cannot reach, not a test mailbox")

    nosend_id, nosend_secret = get("EWSGRAPH_NOSEND_CLIENT_ID"), get("EWSGRAPH_NOSEND_CLIENT_SECRET")
    if bool(nosend_id) != bool(nosend_secret):
        warn("only one of EWSGRAPH_NOSEND_CLIENT_ID and EWSGRAPH_NOSEND_CLIENT_SECRET is set: "
             "the no-send test is skipped")
    if nosend_id and not GUID.fullmatch(nosend_id):
        problem("EWSGRAPH_NOSEND_CLIENT_ID is not a GUID")
    if nosend_id and client and nosend_id.lower() == client.lower():
        problem("EWSGRAPH_NOSEND_CLIENT_ID is the main app: it must be ewsgraph-test-nosend")
    if nosend_secret and GUID.fullmatch(nosend_secret):
        problem("EWSGRAPH_NOSEND_CLIENT_SECRET looks like the secret's ID (a GUID): "
                "it must be the secret's Value")
    if nosend_secret and nosend_secret == secret:
        problem("EWSGRAPH_NOSEND_CLIENT_SECRET is the same as EWSGRAPH_CLIENT_SECRET")

    delegated_id = get("EWSGRAPH_DELEGATED_CLIENT_ID")
    delegated_secret = get("EWSGRAPH_DELEGATED_CLIENT_SECRET")
    if bool(delegated_id) != bool(delegated_secret):
        warn("only one of EWSGRAPH_DELEGATED_CLIENT_ID and EWSGRAPH_DELEGATED_CLIENT_SECRET is set: "
             "the delegated sign-in tests are skipped")
    if delegated_id and not GUID.fullmatch(delegated_id):
        problem("EWSGRAPH_DELEGATED_CLIENT_ID is not a GUID")
    if delegated_id and delegated_id.lower() in {client.lower(), nosend_id.lower()}:
        problem("EWSGRAPH_DELEGATED_CLIENT_ID is another test app: it must be ewsgraph-test-delegated")
    if delegated_secret and GUID.fullmatch(delegated_secret):
        problem("EWSGRAPH_DELEGATED_CLIENT_SECRET looks like the secret's ID (a GUID): "
                "it must be the secret's Value")

    if get("EWSGRAPH_EWS_ENABLED") not in ("", "0", "1"):
        warn("EWSGRAPH_EWS_ENABLED should be 1 or 0; anything but 1 means off")

    for name, text_value in sorted(env.expiries.items()):
        if not get(name):
            continue
        expires = _parse_time(text_value)
        if expires is None:
            warn(f"the expiry comment of {name} is not a date: {text_value!r}")
        elif expires <= now:
            problem(f"{name} expired on {expires:%Y-%m-%d %H:%M} UTC: run setup.ps1 -RotateSecrets")
        elif expires - now <= EXPIRY_WARNING:
            warn(f"{name} expires on {expires:%Y-%m-%d %H:%M} UTC: run setup.ps1 -RotateSecrets soon")

    for name in sorted(key for key in values if key.startswith(PREFIX) and key not in VARIABLES):
        close = difflib.get_close_matches(name, list(VARIABLES), n=1)
        hint = f"; did you mean {close[0]}?" if close else ""
        warn(f"{name} is not a variable ewsgraph reads{hint}")

    if os.name == "posix":
        mode = path.stat().st_mode
        if mode & (stat.S_IRWXG | stat.S_IRWXO):
            warn(f"other users can read {path}: run  chmod 600 {path}")

    with _without_live_environment():
        report.config = load_live_config(path)
    if report.config is None and not report.problems:
        problem("load_live_config rejects the file although every check above passed (please report this)")

    overrides = sorted(key for key in os.environ if key.startswith(PREFIX))
    changed = [key for key in overrides if os.environ[key] != values.get(key)]
    if changed:
        warn("set in this shell's environment, overriding the file for live runs: " + ", ".join(changed))
        if report.config is not None and load_live_config(path) is None:
            warn("with these environment variables load_live_config returns None in this shell, "
                 "so live tests would be skipped: unset them or open a new terminal")
    return report


def _describe(name: str, values: dict[str, str], expiries: dict[str, str]) -> str:
    value = values.get(name, "")
    if not value:
        return "-"
    if name in SECRETS:
        expires = expiries.get(name)
        return "set (hidden)" + (f", expires {expires}" if expires else "")
    return value


def print_report(path: Path, report: Report, out: TextIO) -> None:
    try:
        env = parse_env_file(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError):
        env = EnvFile()
    write = out.write
    write(f"Checking {path}\n\n")
    if env.values:
        for name, role in VARIABLES.items():
            write(f"  {name:<34} {_describe(name, env.values, env.expiries):<44} {role}\n")
        values = env.values
        tests = [
            ("no-send permission test", bool(values.get("EWSGRAPH_NOSEND_CLIENT_ID"))
             and bool(values.get("EWSGRAPH_NOSEND_CLIENT_SECRET"))),
            ("delegated sign-in tests", bool(values.get("EWSGRAPH_DELEGATED_CLIENT_ID"))
             and bool(values.get("EWSGRAPH_DELEGATED_CLIENT_SECRET"))),
            ("out-of-scope (RBAC) 403 test", bool(values.get("EWSGRAPH_OUT_OF_SCOPE_MAILBOX"))),
            ("second mailbox", bool(values.get("EWSGRAPH_MAILBOX_2"))),
            ("exchangelib comparison (EWS)", values.get("EWSGRAPH_EWS_ENABLED") == "1"),
        ]
        write("\nOptional live tests:\n")
        for label, on in tests:
            write(f"  {label:<34} {'on' if on else 'off'}\n")
        write("\n")
    for title, items in (("Problems", report.problems), ("Warnings", report.warnings)):
        if items:
            write(f"{title} ({len(items)}):\n")
            for item in items:
                write(f"  - {item}\n")
            write("\n")
    if report.ready:
        write("Result: ready. load_live_config accepts this file.\n")
    else:
        count = len(report.problems)
        plural = "s" if count != 1 else ""
        write(f"Result: not ready, {count} problem{plural}. Fix them and run this check again.\n")


Runner = Callable[[Sequence[str], dict[str, str]], int]


def _run(args: Sequence[str], env: dict[str, str]) -> int:
    return subprocess.run(list(args), env=env, check=False).returncode


def run_doctor(config: LiveConfig, *, nosend: bool, runner: Runner, out: TextIO) -> int:
    """`ewsgraph doctor` for one app. The secret goes in the child's environment only."""
    env = dict(os.environ)
    if nosend:
        if not (config.nosend_client_id and config.nosend_client_secret):
            out.write("--nosend: EWSGRAPH_NOSEND_CLIENT_ID and _SECRET are not both set\n")
            return EXIT_USAGE
        client_id, secret = config.nosend_client_id, config.nosend_client_secret
    else:
        client_id, secret = config.client_id, config.client_secret
    args = [sys.executable, "-m", "ewsgraph.cli", "doctor", "--tenant-id", config.tenant_id,
            "--client-id", client_id, "--mailbox", config.mailbox]
    if secret:
        env["EWSGRAPH_CLIENT_SECRET"] = secret
        how = "secret passed in EWSGRAPH_CLIENT_SECRET"
    else:
        env.pop("EWSGRAPH_CLIENT_SECRET", None)
        args += ["--certificate", str(config.certificate_path)]
        if config.certificate_thumbprint:
            args += ["--thumbprint", config.certificate_thumbprint]
        how = "certificate"
    app = "ewsgraph-test-nosend" if nosend else "ewsgraph-test"
    out.write(f"\nRunning ewsgraph doctor for {app} ({client_id}), mailbox {config.mailbox}, {how}.\n")
    if nosend:
        out.write("Expected for this app: Mail.Send is reported missing from the token, as intended: "
                  "exit code 3 (could not verify,\nbecause RBAC for Applications could still grant it; "
                  "tests/live checks that sending really fails).\n")
    else:
        out.write("Expected: exit code 0 (ready); 3 (could not verify) while the 403 test (RBAC) is on.\n")
    out.flush()
    return runner(args, env)


def main(argv: Sequence[str] | None = None, *, out: TextIO | None = None, runner: Runner | None = None,
         now: dt.datetime | None = None) -> int:
    out = sys.stdout if out is None else out
    parser = argparse.ArgumentParser(
        prog="check_env.py",
        description="Check .env.live for ewsgraph's live runs. Never prints a secret.",
        epilog="exit codes: 0 ready, 1 problems found, 2 usage error; with --doctor, the doctor's exit code",
    )
    parser.add_argument("path", nargs="?", type=Path, default=ENV_FILE, help=f"default: {ENV_FILE}")
    parser.add_argument("--doctor", action="store_true", help="then run `ewsgraph doctor` with these values")
    parser.add_argument("--nosend", action="store_true", help="with --doctor: check ewsgraph-test-nosend")
    args = parser.parse_args(argv)
    if args.nosend and not args.doctor:
        parser.error("--nosend needs --doctor")

    report = check(args.path, now=now)
    print_report(args.path, report, out)
    if not report.ready:
        return EXIT_PROBLEMS
    if args.doctor:
        assert report.config is not None
        return run_doctor(report.config, nosend=args.nosend, runner=runner or _run, out=out)
    return EXIT_READY


if __name__ == "__main__":
    sys.exit(main())
