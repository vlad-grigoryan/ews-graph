"""The license key (ewsgraph.licensing): the soft runtime check, ``ewsgraph activate``, the license file.
Offline: Polar's license key API is an httpx.MockTransport."""

import argparse
import datetime as dt
import io
import json
import os
import stat
import sys
import warnings

import httpx
import pytest

import ewsgraph
from ewsgraph import Account, Configuration, OAuth2Credentials, licensing
from ewsgraph.licensing import LicenseWarning, _api, _file
from ewsgraph.licensing._api import LicenseAPI
from ewsgraph.licensing.cli import run
from ewsgraph.testing import MockTransport

KEY = "EWSG-38B1-460A-5104"
TENANT = "11111111-2222-3333-4444-555555555555"
NOW = dt.datetime(2026, 11, 15, 12, tzinfo=dt.timezone.utc)
BENEFIT = next(iter(_api.BENEFIT_IDS))
ORG = _api.ORGANIZATION_ID


def key_body(**overrides):
    """Polar's answer to validate: the key, with the buyer, whom the license file must not keep."""
    body = {
        "id": "lk-1",
        "organization_id": ORG,
        "customer_id": "cus-1",
        "customer": {"email": "buyer@example.com", "name": "Buyer"},
        "benefit_id": BENEFIT,
        "key": KEY,
        "display_key": "****-5104",
        "status": "granted",
        "limit_activations": None,
        "usage": 0,
        "limit_usage": None,
        "validations": 1,
        "last_validated_at": None,
        "expires_at": None,
    }
    body.update(overrides)
    return body


def activation(**key_overrides):
    return {
        "id": "act-1",
        "license_key_id": "lk-1",
        "label": TENANT,
        "meta": {},
        "license_key": key_body(limit_activations=3, **key_overrides),
    }


class Service:
    """Polar's license key API, answering from a queue and remembering the requests."""

    def __init__(self, *answers):
        self.answers, self.requests = list(answers), []
        self.api = LicenseAPI(httpx.Client(transport=httpx.MockTransport(self.handle)))

    def handle(self, request):
        fields = json.loads(request.content.decode())
        assert fields.pop("organization_id") == ORG  # every request names ewsgraph's organization
        self.requests.append((request.url.path.rsplit("/", 1)[-1], fields))
        item = self.answers.pop(0)
        if isinstance(item, Exception):
            raise item
        status, body = item if isinstance(item, tuple) else (200, item)
        return httpx.Response(status) if status == 204 else httpx.Response(status, json=body)


@pytest.fixture(autouse=True)
def license_file(tmp_path, monkeypatch):
    monkeypatch.setenv(_file.ENV_FILE, str(tmp_path / "license.json"))
    monkeypatch.setattr(licensing, "_checked", False)
    return tmp_path / "license.json"


def stored(activation_id=None, **overrides):
    record = licensing.record_answer(KEY, TENANT, key_body(), activation_id, now=NOW - dt.timedelta(days=3))
    record.update(overrides)
    _file.save(record)


def warned(fn):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        fn()
    return [str(w.message) for w in caught if issubclass(w.category, LicenseWarning)]


def test_no_license_warns_once_and_the_library_works():
    account = None

    def make():
        nonlocal account
        account = Account("me@example.com", config=Configuration(transport=MockTransport()))

    (message,) = warned(make)
    assert "ewsgraph activate --personal" in message and "ewsgraph activate KEY --tenant TENANT" in message
    assert licensing.BUY_URL in message
    assert account.primary_smtp_address == "me@example.com"
    assert warned(make) == []  # once per process
    assert ewsgraph.LicenseWarning is LicenseWarning


def test_personal_use_and_a_fresh_key_are_silent_and_send_nothing():
    licensing.personal()
    service = Service()
    assert warned(lambda: licensing.check(api=service.api, now=NOW)) == []
    licensing._checked = False
    stored()
    assert warned(lambda: licensing.check(api=service.api, now=NOW)) == [] and service.requests == []


def test_a_key_older_than_30_days_is_validated_again():
    stored(validated_at="2026-10-01T00:00:00Z")
    service = Service(key_body())
    assert warned(lambda: licensing.check(api=service.api, now=NOW)) == []
    assert service.requests == [("validate", {"key": KEY})]
    assert _file.load()["validated_at"] == "2026-11-15T12:00:00Z"


def test_an_activation_is_validated_with_its_id():
    stored("act-1", validated_at="2026-10-01T00:00:00Z")
    service = Service(key_body(limit_activations=3))
    assert warned(lambda: licensing.check(api=service.api, now=NOW)) == []
    assert service.requests == [("validate", {"key": KEY, "activation_id": "act-1"})]


def test_a_revoked_expired_or_unknown_key_warns_and_is_recorded():
    stored(validated_at="2026-10-01T00:00:00Z")
    (message,) = warned(lambda: licensing.check(api=Service(key_body(status="revoked")).api, now=NOW))
    assert "revoked" in message and _file.load()["status"] == "revoked"

    licensing._checked = False
    stored(validated_at="2026-10-01T00:00:00Z")
    expired = key_body(expires_at="2026-11-01T00:00:00Z")
    (message,) = warned(lambda: licensing.check(api=Service(expired).api, now=NOW))
    assert "expired on 2026-11-01" in message

    licensing._checked = False
    stored(validated_at="2026-10-01T00:00:00Z")
    gone = Service((404, {"error": "ResourceNotFound", "detail": "Not found"}))
    (message,) = warned(lambda: licensing.check(api=gone.api, now=NOW))
    assert "does not know this key" in message
    assert _file.load()["status"] == "invalid"


def test_no_network_or_a_server_error_warns_and_keeps_the_record():
    for failure in (httpx.ConnectError("offline"), (502, {"detail": "bad gateway"})):
        licensing._checked = False
        stored(validated_at="2026-10-01T00:00:00Z")
        service = Service(failure)
        (message,) = warned(lambda: licensing.check(api=service.api, now=NOW))  # noqa: B023
        assert "could not check its license again" in message and "works the same" in message
        assert _file.load()["validated_at"] == "2026-10-01T00:00:00Z"


def test_another_tenant_warns():
    stored()
    credentials = OAuth2Credentials("client", "secret", "99999999-2222-3333-4444-555555555555")
    account = type("A", (), {"config": type("C", (), {"credentials": credentials})()})()
    (message,) = warned(lambda: licensing.check(account, now=NOW))
    assert TENANT in message and "one tenant" in message
    licensing._checked = False
    domain = OAuth2Credentials("client", "secret", "contoso.onmicrosoft.com")  # a domain: cannot tell
    account.config.credentials = domain
    assert warned(lambda: licensing.check(account, now=NOW)) == []


def test_a_broken_license_file_warns_instead_of_raising(license_file):
    license_file.write_text("{not json")
    (message,) = warned(lambda: licensing.check(now=NOW))
    assert "could not check its license" in message


def cli(*argv, service=None):
    parser = argparse.ArgumentParser()
    licensing.cli.register(parser.add_subparsers())
    args = parser.parse_args(["activate", *argv])
    out, err = io.StringIO(), io.StringIO()
    code = run(args, api=service.api if service else None, out=out, err=err)
    return code, out.getvalue(), err.getvalue()


def test_activate_records_the_key_for_the_owner_only(license_file):
    service = Service(key_body())  # no activation limit: validate is all
    code, out, _ = cli(KEY, "--tenant", TENANT, service=service)
    assert code == 0 and "Activated for tenant" in out and KEY not in out
    assert service.requests == [("validate", {"key": KEY})]
    record = json.loads(license_file.read_text())
    assert (record["key"], record["activation_id"], record["status"]) == (KEY, None, "granted")
    assert "buyer" not in json.dumps(record).lower() and "cus-1" not in json.dumps(record)
    if os.name == "posix":
        assert stat.S_IMODE(license_file.stat().st_mode) == 0o600
    code, out, _ = cli("--status")
    assert code == 0 and KEY not in out and json.loads(out)["key"] == "…5104"


def test_activate_with_an_activation_limit_records_the_activation(license_file):
    service = Service(key_body(limit_activations=3), activation())
    assert cli(KEY, "--tenant", TENANT, service=service)[0] == 0
    assert service.requests == [("validate", {"key": KEY}), ("activate", {"key": KEY, "label": TENANT})]
    assert json.loads(license_file.read_text())["activation_id"] == "act-1"


def test_activate_refusals():
    unknown = Service((404, {"error": "ResourceNotFound", "detail": "Not found"}))
    code, _, err = cli(KEY, "--tenant", TENANT, service=unknown)
    assert code == 1 and "does not know this key" in err and KEY not in err
    full = Service(
        key_body(limit_activations=1),
        (403, {"error": "NotPermitted", "detail": "License key activation limit already reached"}),
    )
    code, _, err = cli(KEY, "--tenant", TENANT, service=full)
    assert code == 1 and "limit already reached" in err
    code, _, err = cli(KEY, "--tenant", TENANT, service=Service(key_body(status="revoked")))
    assert code == 1 and "revoked" in err
    assert cli(KEY, "--tenant", "not a tenant!")[0] == 2 and cli(KEY)[0] == 2
    code, _, err = cli(KEY, "--tenant", TENANT, service=Service(httpx.ConnectError("offline")))
    assert code == 3 and "Nothing was recorded" in err
    assert _file.load() is None


def test_a_key_of_another_product_is_refused_before_any_activation():
    service = Service(key_body(benefit_id="nixel-benefit", limit_activations=3))
    code, _, err = cli(KEY, "--tenant", TENANT, service=service)
    assert code == 1 and "another SD Software product" in err
    assert [action for action, _ in service.requests] == ["validate"]  # no activation used up
    assert _file.load() is None


def test_personal_and_deactivate(license_file):
    assert cli("--personal")[0] == 0 and _file.load()["use"] == "personal"
    assert cli("--personal", KEY)[0] == 2
    stored("act-1")
    service = Service((204, None))
    code, out, _ = cli("--deactivate", service=service)
    assert code == 0 and not license_file.exists()
    assert service.requests == [("deactivate", {"key": KEY, "activation_id": "act-1"})]
    stored()  # no activation: nothing to free at Polar
    service = Service()
    assert cli("--deactivate", service=service)[0] == 0 and service.requests == []
    assert cli("--deactivate")[0] == 1


def test_a_release_names_the_organization():
    """A release must name ewsgraph's Polar organization and license benefit, and say where a license is
    bought."""
    from importlib.metadata import PackageNotFoundError, version

    try:
        current = version("ewsgraph")
    except PackageNotFoundError:  # pragma: no cover
        pytest.skip("ewsgraph is not installed")
    if "dev" not in current:
        assert _api.ORGANIZATION_ID and _api.BENEFIT_IDS
        assert licensing.BUY_URL.startswith("https://")


def test_the_command_is_registered():
    from ewsgraph.cli import build_parser

    args = build_parser().parse_args(["activate", "--status"])
    assert args.func is run and sys.modules["ewsgraph.licensing.cli"]
