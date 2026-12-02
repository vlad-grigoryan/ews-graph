"""The page the browser shows after a sign-in, instead of MSAL's plain-text one.

MSAL's local listener (acquire_token_interactive) fills these with string.Template and HTML-escapes the
values; the error page uses only the OAuth 2.0 keys MSAL documents ($error, $error_description). The
pages hold no code or token: MSAL receives the code by form_post, so the address bar shows only
http://localhost:<port>/. Self-contained (no external fonts, scripts or images), light and dark.
"""

from __future__ import annotations

from html import escape
from string import Template

_STYLE = """
:root{--bg:#f4f5f7;--card:#fff;--text:#1d2129;--muted:#5c6370;--line:#e3e5e9;--ok:#1a7f4b;--okbg:#e6f4ec;
--bad:#b42318;--badbg:#fdecea}
@media (prefers-color-scheme:dark){:root{--bg:#15171a;--card:#1f2226;--text:#e8eaed;--muted:#a0a6ae;
--line:#30343a;--ok:#4cc38a;--okbg:#173326;--bad:#f97066;--badbg:#3a1c1a}}
*{box-sizing:border-box}
html,body{height:100%;margin:0}
body{background:var(--bg);color:var(--text);display:flex;align-items:center;justify-content:center;
padding:16px;font:16px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,
sans-serif}
main{background:var(--card);border:1px solid var(--line);border-radius:14px;max-width:420px;width:100%;
padding:32px 28px;text-align:center;box-shadow:0 1px 3px rgba(0,0,0,.06)}
.icon{width:56px;height:56px;border-radius:50%;display:inline-flex;align-items:center;
justify-content:center;margin-bottom:16px}
.ok .icon{background:var(--okbg);color:var(--ok)}
.bad .icon{background:var(--badbg);color:var(--bad)}
h1{font-size:20px;font-weight:600;margin:0 0 8px}
p{margin:0;color:var(--muted)}
.detail{margin-top:16px;padding:12px;border-radius:8px;background:var(--bg);font-size:13px;
text-align:left;overflow-wrap:anywhere}
"""

_CHECK = (
    '<svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" '
    'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12.5l4.5 4.5L19 7"/></svg>'
)
_CROSS = (
    '<svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" '
    'stroke-linecap="round" aria-hidden="true"><path d="M7 7l10 10M17 7L7 17"/></svg>'
)


def _page(kind: str, icon: str, title: str, body: str) -> str:
    return (
        '<!doctype html><html lang="en"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{title}</title><style>{_STYLE}</style></head>"
        f'<body><main class="{kind}"><div class="icon">{icon}</div><h1>{title}</h1>{body}</main>'
        "</body></html>"
    )


SIGNED_IN_PAGE = _page(
    "ok", _CHECK, "Signed in",
    "<p>You can close this tab and go back to the application.</p>",
)

# MSAL substitutes $error and $error_description (escaped); a page served by other code passes them
# through sign_in_failed_page().
SIGN_IN_FAILED_TEMPLATE = _page(
    "bad", _CROSS, "Sign-in failed",
    "<p>Go back to the application: it shows what to do.</p>"
    '<div class="detail">$error<br>$error_description</div>',
)


def sign_in_failed_page(error: str, description: str = "") -> str:
    """SIGN_IN_FAILED_TEMPLATE filled in, for a listener that is not MSAL's."""
    return Template(SIGN_IN_FAILED_TEMPLATE).safe_substitute(
        error=escape(error), error_description=escape(description)
    )
