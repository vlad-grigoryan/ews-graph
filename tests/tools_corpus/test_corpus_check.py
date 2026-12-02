"""The corpus check (tools/corpus/check.py) on small made-up projects. Offline; needs exchangelib (in
.venv through the `live` extra, not in .venv310), whose classes give the names to look for."""

import pytest

pytest.importorskip("exchangelib")

from tools.corpus import check  # noqa: E402

import ewsgraph  # noqa: E402

SCRIPT = """
import pathlib
from exchangelib import Account, Credentials, OAuth2Credentials
from exchangelib.services.common import EWSService

def run(account, sock):
    for m in account.inbox.filter(subject__contains="x", is_associated=False).only("subject"):
        print(m.subject)
    account.public_folders_root
    account.protocol.close()
    sock.close()
    pathlib.Path("a").parent.get_children()
    account.inbox.page_size = 50
    creds = Credentials("user", "password")
"""


def project(tmp_path, files):
    root = tmp_path / "owner__repo"
    for rel, text in files.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text)
    return check.check_project(checker_instance(), {"repo": "owner/repo"}, tmp_path)


_CHECKER = None


def checker_instance():
    global _CHECKER
    if _CHECKER is None:
        _CHECKER = check.Checker()
    return _CHECKER


def test_placeholders_and_refusals_are_told_apart():
    assert check.refused(ewsgraph.PostItem) and check.refused(ewsgraph.Credentials)
    assert not check.refused(ewsgraph.Task)  # Microsoft To Do since 15.11.2026
    assert not check.refused(ewsgraph.Message) and not check.refused(ewsgraph.Message.send)
    assert check.refused(ewsgraph.Account.export)


def test_a_script_is_parsed_never_run(tmp_path):
    result = project(tmp_path, {"app/mail.py": SCRIPT + "\nraise SystemExit('ran')\n"})
    keys = {m["key"]: m["problem"] for m in result["matches"]}
    assert result["files"] == ["app/mail.py"]
    assert keys["import:exchangelib.services.common.EWSService"] == "module missing"
    assert keys["import:exchangelib.Credentials"] == "placeholder (raises when used)"
    assert keys["attribute:public_folders_root"] == "missing on Account"
    assert keys["query:is_associated"] == "field not queryable"
    assert (
        "attribute:get_children" in keys
    )  # by name only: a Tk tree's get_children() matches; review.json says "false"
    assert "attribute:page_size" not in keys  # setting an attribute ewsgraph ignores is harmless
    assert "query:subject__contains" not in keys and "import:exchangelib.OAuth2Credentials" not in keys
    close = [m for m in result["matches"] if m["key"] == "attribute:close"]
    assert all("sock" not in w for m in close for w in m["where"])  # only account.protocol.close() counts


def test_unit_tests_are_skipped_but_scripts_named_like_tests_are_kept(tmp_path):
    result = project(
        tmp_path,
        {
            "app/email_microsoft_test.py": "from exchangelib import Account\n",
            "app/test_mail.py": "import pytest\nfrom exchangelib import Account\n",
            "tests/helpers.py": "from exchangelib import Account\n",
            "app/other.py": "print('no exchangelib here')\n",
        },
    )
    assert result["files"] == ["app/email_microsoft_test.py"]


def test_the_review_decides_what_blocks(tmp_path):
    result = project(tmp_path, {"mail.py": SCRIPT})
    review = {
        "*": {"import:exchangelib.Credentials": {"verdict": "other-path", "why": "basic auth"}},
        "owner/repo": {
            m["key"]: {"verdict": "false", "why": "x"}
            for m in result["matches"]
            if m["key"] != "attribute:public_folders_root"
        },
    }
    review["owner/repo"].pop("import:exchangelib.Credentials")
    check.apply_review([result], review)
    assert not result["passes"] and result["blockers"] == ["unreviewed attribute:public_folders_root"]
    review["owner/repo"]["attribute:public_folders_root"] = {"verdict": "confirmed", "why": "never"}
    check.apply_review([result], review)
    assert result["blockers"] == ["never"]
    review["owner/repo"]["attribute:public_folders_root"] = {"verdict": "false", "why": "x"}
    check.apply_review([result], review)
    assert result["passes"] and not result["excluded"]
    broken = project(tmp_path / "b", {"x.py": "from exchangelib import Account\nprint('unterminated\n"})
    check.apply_review([broken], {"owner/repo": {"file:x.py": {"verdict": "excluded", "why": "broken"}}})
    assert broken["excluded"] == "broken" and not broken["passes"]
