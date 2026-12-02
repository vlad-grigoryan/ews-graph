"""exchangelib.autodiscover: ``from ewsgraph import autodiscover`` and ``autodiscover.discover(...)``
import; discover() raises UnsupportedFeature with the reason: Microsoft Graph has one endpoint for
every mailbox, so there is nothing to discover (Account(..., autodiscover=True) is accepted)."""

from __future__ import annotations

from .._planned import discover

__all__ = ["discover"]
