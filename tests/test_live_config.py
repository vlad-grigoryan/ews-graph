"""Offline tests of the live-run configuration loader (wave 3). Integrator-owned."""

from ewsgraph.testing.live import load_live_config


def _clear(monkeypatch):
    import os

    for key in list(os.environ):
        if key.startswith("EWSGRAPH_"):
            monkeypatch.delenv(key, raising=False)


def test_disabled_without_flag(tmp_path, monkeypatch):
    _clear(monkeypatch)
    f = tmp_path / ".env.live"
    f.write_text("EWSGRAPH_TENANT_ID=t\nEWSGRAPH_CLIENT_ID=c\nEWSGRAPH_CLIENT_SECRET=s\nEWSGRAPH_MAILBOX=a@b.com\n")
    assert load_live_config(f) is None


def test_file_values_and_env_override(tmp_path, monkeypatch):
    _clear(monkeypatch)
    f = tmp_path / ".env.live"
    f.write_text(
        "# comment\nEWSGRAPH_LIVE=1\nEWSGRAPH_TENANT_ID=t\nEWSGRAPH_CLIENT_ID=c\n"
        "EWSGRAPH_CLIENT_SECRET='s3cr3t'\nEWSGRAPH_MAILBOX=a@b.com\nEWSGRAPH_EWS_ENABLED=1\n"
    )
    monkeypatch.setenv("EWSGRAPH_MAILBOX", "other@b.com")
    cfg = load_live_config(f)
    assert cfg.mailbox == "other@b.com" and cfg.client_secret == "s3cr3t" and cfg.ews_enabled
    assert "s3cr3t" not in repr(cfg)


def test_incomplete_config_is_none(tmp_path, monkeypatch):
    _clear(monkeypatch)
    f = tmp_path / ".env.live"
    f.write_text("EWSGRAPH_LIVE=1\nEWSGRAPH_TENANT_ID=t\nEWSGRAPH_CLIENT_ID=c\nEWSGRAPH_MAILBOX=a@b.com\n")
    assert load_live_config(f) is None  # neither secret nor certificate


def _delegated_config(tmp_path, monkeypatch):
    _clear(monkeypatch)
    f = tmp_path / ".env.live"
    f.write_text(
        "EWSGRAPH_LIVE=1\nEWSGRAPH_TENANT_ID=t\nEWSGRAPH_CLIENT_ID=c\nEWSGRAPH_CLIENT_SECRET=s\n"
        "EWSGRAPH_MAILBOX=a@b.com\nEWSGRAPH_DELEGATED_CLIENT_ID=d\nEWSGRAPH_DELEGATED_CLIENT_SECRET=ds\n"
    )
    return load_live_config(f)


def test_delegated_token_is_saved_owner_only_and_read_back(tmp_path, monkeypatch):
    import json
    import stat

    from ewsgraph.testing.live import live_delegated_credentials, save_delegated_token

    cfg = _delegated_config(tmp_path, monkeypatch)
    assert (cfg.delegated_client_id, cfg.delegated_client_secret) == ("d", "ds")
    path = tmp_path / "out" / "delegated-token.json"
    save_delegated_token({"access_token": "at", "refresh_token": "rt-1"}, path)
    assert stat.S_IMODE(path.stat().st_mode) == 0o600
    assert set(json.loads(path.read_text())) == {"refresh_token", "saved_at"}  # never the access token
    credentials = live_delegated_credentials(cfg, path)
    assert credentials.delegated and credentials.access_token == {"refresh_token": "rt-1"}
    credentials.on_token_auto_refreshed({"access_token": "new", "refresh_token": "rt-2"})
    assert json.loads(path.read_text())["refresh_token"] == "rt-2"  # a rotated token is saved back


def test_delegated_credentials_explain_what_is_missing(tmp_path, monkeypatch):
    import dataclasses

    import pytest

    from ewsgraph.testing.live import live_delegated_credentials

    cfg = _delegated_config(tmp_path, monkeypatch)
    with pytest.raises(LookupError, match="delegated_login.py"):
        live_delegated_credentials(cfg, tmp_path / "missing.json")
    with pytest.raises(LookupError, match="setup.ps1"):
        live_delegated_credentials(dataclasses.replace(cfg, delegated_client_secret=None))


def test_delegated_login_url_and_listener(tmp_path, monkeypatch):
    import importlib.util
    import threading
    import urllib.error
    import urllib.request
    from pathlib import Path
    from urllib.parse import parse_qs, urlsplit

    spec = importlib.util.spec_from_file_location(
        "tools_tenant_delegated_login", Path(__file__).parents[1] / "tools" / "tenant" / "delegated_login.py"
    )
    login = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(login)
    cfg = _delegated_config(tmp_path, monkeypatch)
    query = parse_qs(urlsplit(login.authorize_url(cfg, "st4te")).query)
    assert query["client_id"] == ["d"] and query["state"] == ["st4te"] and query["login_hint"] == ["a@b.com"]
    assert query["redirect_uri"] == ["http://localhost:8400/ewsgraph-callback"]
    assert query["scope"] == ["https://graph.microsoft.com/.default offline_access openid profile"]
    assert query["response_mode"] == ["form_post"]  # the code never shows in the address bar

    monkeypatch.setattr(login, "DELEGATED_REDIRECT_URI", "http://localhost:8411/ewsgraph-callback")
    got = {}
    waiter = threading.Thread(target=lambda: got.setdefault("code", login.wait_for_code("st4te", 10)))
    waiter.start()
    url = "http://127.0.0.1:8411/ewsgraph-callback"
    for _ in range(50):
        try:  # a GET (a code in the query) is refused: Entra ID posts the form
            urllib.request.urlopen(url + "?code=stolen&state=st4te", timeout=1)
        except urllib.error.HTTPError as exc:
            assert exc.code == 405
            break
        except OSError:
            threading.Event().wait(0.1)
    body = urllib.request.urlopen(url, data=b"code=the-code&state=st4te", timeout=1).read()
    waiter.join(10)
    assert got == {"code": "the-code"}
    assert b"<title>Signed in</title>" in body and b"the-code" not in body
