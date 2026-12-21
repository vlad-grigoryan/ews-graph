import json
import sys

import pytest

from ewsgraph.cli import main


def test_missing_extra(tmp_path, monkeypatch, capsys):
    monkeypatch.setitem(sys.modules, "exchangelib", None)
    assert main(["scan", str(tmp_path)]) == 2
    assert "ewsgraph[scan]" in capsys.readouterr().err


def test_scan_tree(tmp_path, capsys):
    pytest.importorskip("exchangelib")
    app = tmp_path / "mail.py"
    app.write_text("import os, exchangelib as ex\nraise RuntimeError('never run')\n")
    hidden = tmp_path / ".venv"
    hidden.mkdir()
    (hidden / "invalid.py").write_text("def (")
    assert main(["scan", str(tmp_path), "--json"]) == 0
    assert json.loads(capsys.readouterr().out) == {
        "files_scanned": 1,
        "import_files": ["mail.py"],
        "findings": [],
    }
    app.write_text("from exchangelib import Account\naccount.public_folders_root\n")
    assert main(["scan", str(app)]) == 1
    out = capsys.readouterr().out
    assert "mail.py:2" in out and "public_folders_root" in out


@pytest.mark.parametrize("source", ["# from exchangelib import Account", "import exchangelib\ndef ("])
def test_inconclusive(tmp_path, source):
    pytest.importorskip("exchangelib")
    (tmp_path / "main.py").write_text(source)
    assert main(["scan", str(tmp_path)]) == 2


def test_invalid_target(tmp_path):
    assert main(["scan", str(tmp_path / "missing")]) == 2


def test_legacy_imports_absent_from_both_libraries(tmp_path, capsys):
    pytest.importorskip("exchangelib")
    path = tmp_path / "legacy.py"
    path.write_text(
        "from exchangelib import ServiceAccount as SA\n"
        "import exchangelib as ex\n"
        "ex.ServiceAccount()\n"
        "from exchangelib.credentials import ServiceAccount\n"
        "from exchangelib import NoSuchName\n"
        "ex.credentials.ServiceAccount()\n"
        "from exchangelib import Account\n"
        "Account.dynamic_attribute = 1\n"
        "ex.credentials.DEFAULT_TIMEZONE = None\n"
    )
    assert main(["scan", str(path), "--json"]) == 1
    findings = json.loads(capsys.readouterr().out)["findings"]
    assert {(f["kind"], f["name"], *f["where"]) for f in findings} == {
        ("import", "exchangelib.ServiceAccount", "legacy.py:1"),
        ("attribute", "exchangelib.ServiceAccount", "legacy.py:3"),
        ("import", "exchangelib.credentials.ServiceAccount", "legacy.py:4"),
        ("import", "exchangelib.NoSuchName", "legacy.py:5"),
        ("attribute", "exchangelib.credentials.ServiceAccount", "legacy.py:6"),
    }
    assert all("installed exchangelib" in f["detail"] for f in findings)


def test_folder_and_pathlib_parts(tmp_path, capsys):
    pytest.importorskip("exchangelib")
    path = tmp_path / "folders.py"
    path.write_text(
        "from pathlib import Path\n"
        "from exchangelib import Account\n"
        "def names(account):\n"
        "    return account.msg_folder_root.parts, Path('a/b').parts\n"
    )
    assert main(["scan", str(path), "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["findings"] == []


def test_unrelated_email_address_and_imap_client(tmp_path, capsys):
    pytest.importorskip("exchangelib")
    path = tmp_path / "mail.py"
    path.write_text(
        "from exchangelib import Account, OAuth2LegacyCredentials\n"
        "def imap(self, address):\n"
        "    return address.domain, self.conn.client.authenticate('XOAUTH2')\n"
        "def ews(account, credentials):\n"
        "    return account.domain, credentials.client\n"
    )
    assert main(["scan", str(path), "--json"]) == 1
    findings = json.loads(capsys.readouterr().out)["findings"]
    assert {f["name"]: f["where"] for f in findings} == {
        "domain": ["mail.py:5"],
        "client": ["mail.py:5"],
    }
