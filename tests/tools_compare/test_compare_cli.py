"""The command line of tools/compare_ews/compare.py: exit codes, report, refusals. Offline.

Every test passes its own --env-file (or none that exists) and clears EWSGRAPH_* variables, so a real
.env.live in the project root is never read.
"""

import datetime as dt
import io
import os
import subprocess
import sys
from pathlib import Path

import pytest
from compare_fakes import FakeAccount, dataset
from tools.compare_ews.compare import EWS_SHUTDOWN, main
from tools.compare_ews.scenarios import DEFAULT_SCENARIO

ROOT = Path(__file__).resolve().parents[2]
SECRET = "s3cr3t-client-value"


def env_file(tmp_path, *, ews=True, live=True):
    path = tmp_path / ".env.live"
    lines = [
        f"EWSGRAPH_LIVE={'1' if live else '0'}",
        "EWSGRAPH_TENANT_ID=00000000-0000-0000-0000-000000000001",
        "EWSGRAPH_CLIENT_ID=00000000-0000-0000-0000-000000000002",
        f"EWSGRAPH_CLIENT_SECRET={SECRET}",
        "EWSGRAPH_MAILBOX=user@example.com",
    ]
    if ews:
        lines.append("EWSGRAPH_EWS_ENABLED=1")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


class Factory:
    def __init__(self, graph_rows=None):
        self.graph_rows = graph_rows
        self.calls = []

    def __call__(self, config, mailbox):
        self.calls.append((config, mailbox))
        return FakeAccount("exchangelib"), FakeAccount("ewsgraph", self.graph_rows)


def call(argv, **kwargs):
    out, err = io.StringIO(), io.StringIO()
    kwargs.setdefault("today", dt.date(2026, 11, 9))
    code = main(argv, out=out, err=err, **kwargs)
    return code, out.getvalue(), err.getvalue()


def test_equal_mailboxes_exit_0_with_the_report(tmp_path, clean_env):
    factory = Factory()
    code, out, err = call(["--env-file", str(env_file(tmp_path))], account_factory=factory)
    assert code == 0, out + err
    assert "mailbox user@example.com" in out
    assert "run parameters: calendar=2026-10-10..2027-03-09, sender=user@example.com" in out
    assert out.rstrip().endswith(f"Result: all {len(DEFAULT_SCENARIO)} steps are the same.")
    assert factory.calls[0][1] == "user@example.com"
    assert SECRET not in out + err


def test_differences_exit_1(tmp_path, clean_env):
    rows = dataset()
    rows[0] = dict(rows[0], subject="Other")
    code, out, _ = call(["--env-file", str(env_file(tmp_path))], account_factory=Factory(rows))
    assert code == 1
    assert "[DIFF] inbox_latest_50" in out
    assert "subject of <m0@example.com>: exchangelib 'Subject 0', ewsgraph 'Other'" in out


def test_mailbox_and_sender_options(tmp_path, clean_env):
    factory = Factory()
    argv = [
        "--env-file",
        str(env_file(tmp_path)),
        "--mailbox",
        "shared@example.com",
        "--sender",
        "boss@example.com",
    ]
    code, out, _ = call(argv, account_factory=factory)
    assert code == 0
    assert factory.calls[0][1] == "shared@example.com"
    assert "sender=boss@example.com" in out
    assert "[same] inbox_from_sender_latest_50: 3 items on both sides" in out


def test_selected_steps_only(tmp_path, clean_env):
    argv = ["--env-file", str(env_file(tmp_path)), "--steps", "inbox_count,msg_folder_root_children"]
    code, out, _ = call(argv, account_factory=Factory())
    assert code == 0
    assert "inbox_count" in out and "msg_folder_root_children" in out and "inbox_latest_50" not in out


def test_unknown_step_exit_2(tmp_path, clean_env):
    code, _, err = call(["--env-file", str(env_file(tmp_path)), "--steps", "nope"], account_factory=Factory())
    assert code == 2 and "unknown step(s): nope" in err


def test_list_steps_needs_no_configuration(tmp_path, clean_env):
    code, out, _ = call(["--env-file", str(tmp_path / "missing"), "--list-steps"])
    assert code == 0
    assert out.splitlines()[0].startswith("inbox_latest_50")


def test_no_live_configuration_exit_2(tmp_path, clean_env):
    factory = Factory()
    code, out, err = call(["--env-file", str(tmp_path / "missing")], account_factory=factory)
    assert code == 2 and out == "" and "no live configuration" in err and not factory.calls
    code, _, err = call(["--env-file", str(env_file(tmp_path, live=False))], account_factory=factory)
    assert code == 2 and not factory.calls


def test_ews_not_enabled_exit_2(tmp_path, clean_env):
    factory = Factory()
    code, _, err = call(["--env-file", str(env_file(tmp_path, ews=False))], account_factory=factory)
    assert code == 2 and "EWSGRAPH_EWS_ENABLED" in err and not factory.calls


def test_account_setup_failure_exit_2_without_secrets(tmp_path, clean_env):
    def broken(config, mailbox):
        raise RuntimeError(f"token refused at https://login.example/token?client_secret={SECRET}")

    code, out, err = call(["--env-file", str(env_file(tmp_path))], account_factory=broken)
    assert code == 2 and "could not set up the accounts: RuntimeError" in err
    assert SECRET not in out + err


def test_warning_after_the_ews_shutdown(tmp_path, clean_env):
    argv = ["--env-file", str(env_file(tmp_path))]
    _, _, before = call(argv, account_factory=Factory(), today=EWS_SHUTDOWN - dt.timedelta(days=1))
    _, _, after = call(argv, account_factory=Factory(), today=EWS_SHUTDOWN)
    assert "switched off" not in before and "switched off on 2027-04-01" in after


def test_usage_error_exit_2(clean_env, capsys):
    code, _, _ = call(["--no-such-option"])
    assert code == 2


@pytest.mark.parametrize(("argv", "expected"), [(["--list-steps"], 0), (["--env-file", "MISSING"], 2)])
def test_runs_as_a_script(tmp_path, argv, expected):
    argv = [str(tmp_path / "missing") if a == "MISSING" else a for a in argv]
    env = {k: v for k, v in os.environ.items() if not k.startswith("EWSGRAPH_")}
    result = subprocess.run(
        [sys.executable, str(ROOT / "tools" / "compare_ews" / "compare.py"), *argv],
        capture_output=True,
        text=True,
        env=env,
        cwd=tmp_path,
        timeout=60,
    )
    assert result.returncode == expected, result.stderr
    if expected == 0:
        assert "msg_folder_root_children" in result.stdout
