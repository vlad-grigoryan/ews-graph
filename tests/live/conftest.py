from __future__ import annotations

import json
import os
from pathlib import Path
from urllib.parse import quote

import pytest
from helpers import CleanupRegistry, run_prefix

from ewsgraph.contracts import GraphRequest
from ewsgraph.folders import Folder, WellKnownFolder
from ewsgraph.testing.live import live_account, load_live_config


@pytest.fixture(scope="session")
def live_config():
    config = load_live_config()
    if config is None:
        pytest.skip("Live tenant configuration is not enabled")
    if os.environ.get("PYTEST_XDIST_WORKER") or os.environ.get("PYTEST_XDIST_WORKER_COUNT"):
        pytest.fail("Live tests must run serially, without pytest-xdist")
    return config


@pytest.fixture(scope="session")
def run(live_config):
    account = live_account(live_config)
    prefix = run_prefix()
    observations = {"run_prefix": prefix, "observations": {}}
    registry = CleanupRegistry()
    report = Path(__file__).parent / "out" / (prefix + ".json")

    def request(method, path, **kwargs):
        return account.transport.send(
            GraphRequest(method, path, mailbox=account.primary_smtp_address, **kwargs)
        )

    def sweep():
        # Scan known folders as well as the fixture folder. This catches sent copies and messages
        # whose POST or move succeeded but returned an unknown outcome.
        failures = []
        folders = [account.inbox, account.sent, account.drafts, account.trash]
        if fixture_folder:
            folders.append(fixture_folder)
        if observations["observations"].get("soft_delete_attempted"):
            folders.append(WellKnownFolder(account, "recoverableitemsdeletions"))
        for folder in folders:
            try:
                for message in list(folder.filter(subject__startswith=prefix)):
                    try:
                        message.delete()
                    except Exception as exc:
                        failures.append(type(exc).__name__)
            except Exception as exc:
                failures.append(type(exc).__name__)
        if failures:
            observations["cleanup_sweep_failures"] = failures  # error types only, like cleanup_failures
            raise RuntimeError("cleanup sweep failed: " + ", ".join(failures))

    # Register cleanup before creation, including the unknown-outcome case.
    fixture_folder = None
    def cleanup_folders():
        for child in list(account.msg_folder_root.children):
            if child.name == prefix:
                request("DELETE", f"{account.mailbox_path}/mailFolders/{quote(child.id, safe='')}")
    registry.add(cleanup_folders)
    registry.add(sweep)
    try:
        response = request("POST", f"{account.mailbox_path}/mailFolders/msgfolderroot/childFolders",
                           json={"displayName": prefix})
        fixture_folder = Folder(account, response.json["id"])
        yield account, fixture_folder, prefix, observations["observations"]
    finally:
        failures = registry.run()
        observations["cleanup_failures"] = failures
        report.parent.mkdir(exist_ok=True)
        report.write_text(json.dumps(observations, indent=2, sort_keys=True) + "\n", encoding="utf-8")
        account.config.transport.close()
        if failures:
            pytest.fail("Tenant cleanup failed: " + ", ".join(failures))
