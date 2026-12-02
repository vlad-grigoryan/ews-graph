"""Guards for every offline test."""

from __future__ import annotations

import pytest


@pytest.fixture(autouse=True)
def _no_browser_sign_in(request, monkeypatch):
    """An offline test must never open a real browser sign-in (O365InteractiveCredentials does on
    creation). Tests that need it replace msal.PublicClientApplication with a fake."""
    if request.node.get_closest_marker("live"):
        return
    try:
        import msal
    except ImportError:  # pragma: no cover - msal is a dependency
        return

    def refuse(*args, **kwargs):
        raise RuntimeError("an offline test tried to open a browser sign-in; use a fake MSAL app")

    monkeypatch.setattr(msal.PublicClientApplication, "acquire_token_interactive", refuse)


@pytest.fixture(autouse=True)
def _no_license_check(request, monkeypatch):
    """The license check runs once per process and warns (ewsgraph.licensing); offline tests other
    than its own must not depend on the developer's license file."""
    if request.node.get_closest_marker("live") or "tests/licensing" in str(request.node.fspath):
        return
    import ewsgraph.licensing

    monkeypatch.setattr(ewsgraph.licensing, "_checked", True)
