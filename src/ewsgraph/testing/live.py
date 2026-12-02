"""Configuration for runs against a real Microsoft 365 tenant (wave 3). Integrator-owned.

Nothing here touches the network by itself. Values come from environment variables, falling back to a
dotenv-style file `.env.live` in the project root (written by tools/tenant/setup.ps1, never committed).

    EWSGRAPH_LIVE=1                      required to enable live runs at all
    EWSGRAPH_TENANT_ID, EWSGRAPH_CLIENT_ID
    EWSGRAPH_CLIENT_SECRET               or EWSGRAPH_CERTIFICATE_PATH (+ EWSGRAPH_CERTIFICATE_THUMBPRINT,
                                         EWSGRAPH_CERTIFICATE_PASSPHRASE for an encrypted key)
    EWSGRAPH_MAILBOX                     licensed test mailbox (sends to itself)
    EWSGRAPH_MAILBOX_2                   optional second mailbox (e.g. a shared mailbox)
    EWSGRAPH_OUT_OF_SCOPE_MAILBOX        optional mailbox the app must NOT reach (RBAC scope test)
    EWSGRAPH_NOSEND_CLIENT_ID / _SECRET  optional second app without Mail.Send (permission test)
    EWSGRAPH_DELEGATED_CLIENT_ID / _SECRET  optional app for signing in as the mailbox user (delegated
                                         tests); the user's refresh token is in DELEGATED_TOKEN_FILE,
                                         written by tools/tenant/delegated_login.py
    EWSGRAPH_EWS_ENABLED=1               EWS is still allowed for this app (exchangelib comparison)
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

ENV_FILE = Path(__file__).resolve().parents[3] / ".env.live"
# git-ignored, removed by tools/tenant/teardown.ps1; holds the mailbox user's refresh token (mode 600)
DELEGATED_TOKEN_FILE = ENV_FILE.parent / "tools" / "tenant" / "out" / "delegated-token.json"
DELEGATED_REDIRECT_URI = "http://localhost:8400/ewsgraph-callback"  # as tools/tenant/common.ps1 registers it


def _read_env_file(path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not path.is_file():
        return values
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        values[key.strip()] = value.strip().strip('"').strip("'")
    return values


@dataclass(frozen=True)
class LiveConfig:
    tenant_id: str
    client_id: str
    mailbox: str
    client_secret: str | None = None
    certificate_path: str | None = None
    certificate_thumbprint: str | None = None
    certificate_passphrase: str | None = None
    mailbox_2: str | None = None
    out_of_scope_mailbox: str | None = None
    nosend_client_id: str | None = None
    nosend_client_secret: str | None = None
    delegated_client_id: str | None = None
    delegated_client_secret: str | None = None
    ews_enabled: bool = False

    def __repr__(self) -> str:  # never print secrets
        return (
            f"LiveConfig(tenant_id={self.tenant_id!r}, client_id={self.client_id!r}, "
            f"mailbox={self.mailbox!r})"
        )


def load_live_config(env_file: Path | None = None) -> LiveConfig | None:
    """The live configuration, or None when live runs are not enabled or incomplete."""
    file_values = _read_env_file(env_file or ENV_FILE)

    def get(name: str) -> str | None:
        value = os.environ.get(name, file_values.get(name))
        return value or None

    if get("EWSGRAPH_LIVE") != "1":
        return None
    tenant, client, mailbox = get("EWSGRAPH_TENANT_ID"), get("EWSGRAPH_CLIENT_ID"), get("EWSGRAPH_MAILBOX")
    secret, cert = get("EWSGRAPH_CLIENT_SECRET"), get("EWSGRAPH_CERTIFICATE_PATH")
    if not (tenant and client and mailbox and (secret or cert)):
        return None
    return LiveConfig(
        tenant_id=tenant,
        client_id=client,
        mailbox=mailbox,
        client_secret=secret,
        certificate_path=cert,
        certificate_thumbprint=get("EWSGRAPH_CERTIFICATE_THUMBPRINT"),
        certificate_passphrase=get("EWSGRAPH_CERTIFICATE_PASSPHRASE"),
        mailbox_2=get("EWSGRAPH_MAILBOX_2"),
        out_of_scope_mailbox=get("EWSGRAPH_OUT_OF_SCOPE_MAILBOX"),
        nosend_client_id=get("EWSGRAPH_NOSEND_CLIENT_ID"),
        nosend_client_secret=get("EWSGRAPH_NOSEND_CLIENT_SECRET"),
        delegated_client_id=get("EWSGRAPH_DELEGATED_CLIENT_ID"),
        delegated_client_secret=get("EWSGRAPH_DELEGATED_CLIENT_SECRET"),
        ews_enabled=get("EWSGRAPH_EWS_ENABLED") == "1",
    )


def live_credentials(config: LiveConfig, *, nosend: bool = False):
    """OAuth2Credentials for the main app, or for the app without Mail.Send."""
    from ..auth import OAuth2Credentials

    if nosend:
        if not (config.nosend_client_id and config.nosend_client_secret):
            raise LookupError("EWSGRAPH_NOSEND_CLIENT_ID/_SECRET are not set")
        return OAuth2Credentials(config.nosend_client_id, config.nosend_client_secret, config.tenant_id)
    if config.client_secret:
        return OAuth2Credentials(config.client_id, config.client_secret, config.tenant_id)
    from pathlib import Path as _P

    key = _P(config.certificate_path).read_text(encoding="utf-8")
    cert = {"private_key": key}
    if config.certificate_thumbprint:
        cert["thumbprint"] = config.certificate_thumbprint
    if config.certificate_passphrase:
        cert["passphrase"] = config.certificate_passphrase
    return OAuth2Credentials(config.client_id, tenant_id=config.tenant_id, certificate=cert)


def live_account(config: LiveConfig, mailbox: str | None = None, *, nosend: bool = False):
    from ..account import Account
    from ..configuration import Configuration

    credentials = live_credentials(config, nosend=nosend)
    return Account(mailbox or config.mailbox, config=Configuration(credentials=credentials))


def save_delegated_token(token: dict, path: Path | None = None) -> None:
    """Keep the refresh token (only that, and the time) in DELEGATED_TOKEN_FILE, owner-readable only."""
    import json
    import time

    path = path or DELEGATED_TOKEN_FILE
    path.parent.mkdir(parents=True, exist_ok=True)
    data = {"refresh_token": token["refresh_token"], "saved_at": int(time.time())}
    descriptor = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
        json.dump(data, handle)
    os.chmod(path, 0o600)


def live_delegated_credentials(config: LiveConfig, path: Path | None = None):
    """OAuth2AuthorizationCodeCredentials of the delegated app, from the saved refresh token. Every
    renewed token's refresh token is saved back (Entra ID may rotate it). LookupError when the app or
    the saved token is missing."""
    import json

    from ..auth import OAuth2AuthorizationCodeCredentials

    path = path or DELEGATED_TOKEN_FILE
    if not (config.delegated_client_id and config.delegated_client_secret):
        raise LookupError("EWSGRAPH_DELEGATED_CLIENT_ID/_SECRET are not set (run tools/tenant/setup.ps1)")
    if not path.is_file():
        raise LookupError(f"{path} is missing: run tools/tenant/delegated_login.py to sign in as the user")
    refresh_token = json.loads(path.read_text(encoding="utf-8"))["refresh_token"]

    class SavingCredentials(OAuth2AuthorizationCodeCredentials):
        def on_token_auto_refreshed(self, access_token):
            super().on_token_auto_refreshed(access_token)
            if access_token.get("refresh_token"):
                save_delegated_token(access_token, path)

    return SavingCredentials(
        client_id=config.delegated_client_id,
        client_secret=config.delegated_client_secret,
        tenant_id=config.tenant_id,
        access_token={"refresh_token": refresh_token},
    )
