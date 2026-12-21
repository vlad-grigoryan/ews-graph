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
