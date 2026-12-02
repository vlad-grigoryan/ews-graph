"""Sign in as the test mailbox's user, for the delegated live tests. Prints no token or secret.

    .venv/bin/python tools/tenant/delegated_login.py               # authorization code flow (default)
    .venv/bin/python tools/tenant/delegated_login.py --interactive # O365InteractiveConfiguration
    .venv/bin/python tools/tenant/delegated_login.py --check       # the saved refresh token still works

The default run is the authorization code flow, as a web app does it: a browser window opens at
Entra ID's sign-in page, the user signs in there (the script never sees the password), Entra ID posts
the code (response_mode=form_post, so it never shows in the address bar or the browser history) to this
script's listener at http://localhost:8400/ewsgraph-callback, and
ewsgraph.OAuth2AuthorizationCodeCredentials redeems it. The refresh token is saved to
tools/tenant/out/delegated-token.json (mode 600, git-ignored, removed by teardown.ps1); the live tests
use it. --interactive signs in through O365InteractiveConfiguration (MSAL opens the browser) and reads
the inbox once; nothing is saved.

Needs EWSGRAPH_DELEGATED_CLIENT_ID and _SECRET in .env.live (tools/tenant/setup.ps1 writes them).
"""

from __future__ import annotations

import argparse
import http.server
import secrets
import sys
import threading
import webbrowser
from collections.abc import Sequence
from urllib.parse import parse_qs, urlencode, urlsplit

from ewsgraph import DELEGATE, Account, Configuration, O365InteractiveConfiguration
from ewsgraph.auth import OAuth2AuthorizationCodeCredentials, decode_payload
from ewsgraph.auth._pages import SIGNED_IN_PAGE, sign_in_failed_page
from ewsgraph.contracts import GRAPH_SCOPE
from ewsgraph.testing.live import (
    DELEGATED_REDIRECT_URI,
    DELEGATED_TOKEN_FILE,
    LiveConfig,
    live_delegated_credentials,
    load_live_config,
    save_delegated_token,
)

TIMEOUT = 300  # seconds to finish the sign-in in the browser


def _config() -> LiveConfig:
    config = load_live_config()
    if config is None:
        sys.exit(".env.live is missing or incomplete: run tools/tenant/setup.ps1 first")
    if not (config.delegated_client_id and config.delegated_client_secret):
        sys.exit("EWSGRAPH_DELEGATED_CLIENT_ID/_SECRET are not in .env.live: run tools/tenant/setup.ps1")
    return config


def authorize_url(config: LiveConfig, state: str) -> str:
    query = {
        "client_id": config.delegated_client_id,
        "response_type": "code",
        "redirect_uri": DELEGATED_REDIRECT_URI,
        "response_mode": "form_post",
        "scope": f"{GRAPH_SCOPE} offline_access openid profile",
        "state": state,
        "login_hint": config.mailbox,
    }
    return f"https://login.microsoftonline.com/{config.tenant_id}/oauth2/v2.0/authorize?{urlencode(query)}"


def wait_for_code(state: str, timeout: float = TIMEOUT) -> str:
    """Listen on the redirect URI's port until Entra ID redirects the browser there."""
    target = urlsplit(DELEGATED_REDIRECT_URI)
    result: dict[str, str] = {}
    done = threading.Event()

    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self):  # noqa: N802 (http.server's name)
            # form_post: Entra ID never sends the code in a GET; a GET here is a stray or replayed request
            self._send(404 if urlsplit(self.path).path != target.path else 405, "")

        def do_POST(self):  # noqa: N802
            if urlsplit(self.path).path != target.path:
                self._send(404, "")
                return
            length = int(self.headers.get("Content-Length") or 0)
            params = {k: v[0] for k, v in parse_qs(self.rfile.read(length).decode("utf-8")).items()}
            if params.get("state") != state:
                result["error"] = "state_mismatch"
            elif "code" in params:
                result["code"] = params["code"]
            else:
                result["error"] = params.get("error", "no_code")
                result["description"] = params.get("error_description", "")
            if "code" in result:
                self._send(200, SIGNED_IN_PAGE)
            else:
                self._send(400, sign_in_failed_page(result["error"], result.get("description", "")))
            done.set()

        def _send(self, status: int, page: str):
            body = page.encode()
            self.send_response(status)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args):  # keep the listener quiet in the terminal
            pass

    server = http.server.HTTPServer(("127.0.0.1", target.port or 80), Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        if not done.wait(timeout):
            sys.exit(f"No sign-in within {timeout} s.")
    finally:
        server.shutdown()
        server.server_close()
    if "code" not in result:
        sys.exit(f"Entra ID returned no code: {result.get('error')} {result.get('description', '')}".strip())
    return result["code"]


def describe(token: str) -> str:
    claims = decode_payload(token)
    user = claims.get("upn") or claims.get("preferred_username") or "?"
    return f"user {user}, audience {claims.get('aud')}, delegated permissions: {claims.get('scp')}"


def _inbox_count(account: Account) -> int:
    return account.inbox.all().count()


def login(config: LiveConfig) -> int:
    state = secrets.token_urlsafe(16)
    url = authorize_url(config, state)
    print(f"Opening the sign-in page for {config.mailbox} in the browser. Sign in there; "
          f"this script waits up to {TIMEOUT // 60} minutes.")
    if not webbrowser.open(url):
        print("Could not open a browser. Open this address yourself:\n" + url)
    code = wait_for_code(state)

    class Saving(OAuth2AuthorizationCodeCredentials):
        def on_token_auto_refreshed(self, access_token):
            super().on_token_auto_refreshed(access_token)
            save_delegated_token(access_token)

    credentials = Saving(
        code,
        client_id=config.delegated_client_id,
        client_secret=config.delegated_client_secret,
        tenant_id=config.tenant_id,
        redirect_uri=DELEGATED_REDIRECT_URI,
    )
    token = credentials.get_token()
    print("Signed in: " + describe(token))
    account = Account(config.mailbox, credentials=credentials, access_type=DELEGATE)
    print(f"Inbox as this user: {_inbox_count(account)} messages")
    print(f"Refresh token saved to {DELEGATED_TOKEN_FILE} (mode 600).")
    print("Next: .venv/bin/pytest -m live tests/live")
    return 0


def interactive(config: LiveConfig) -> int:
    configuration = O365InteractiveConfiguration(
        config.delegated_client_id, config.mailbox, tenant_id=config.tenant_id
    )
    print("Signed in: " + describe(configuration.credentials.get_token()))
    account = Account(config.mailbox, config=configuration, access_type=DELEGATE)
    print(f"Inbox as this user: {_inbox_count(account)} messages (nothing saved)")
    return 0


def check(config: LiveConfig) -> int:
    credentials = live_delegated_credentials(config)
    account = Account(config.mailbox, config=Configuration(credentials=credentials), access_type=DELEGATE)
    print("Refresh token works: " + describe(credentials.get_token()))
    print(f"Inbox as this user: {_inbox_count(account)} messages")
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--interactive", action="store_true",
                      help="sign in with O365InteractiveConfiguration")
    mode.add_argument("--check", action="store_true", help="check the saved refresh token")
    args = parser.parse_args(argv)
    config = _config()
    if args.interactive:
        return interactive(config)
    if args.check:
        return check(config)
    return login(config)


if __name__ == "__main__":
    sys.exit(main())
