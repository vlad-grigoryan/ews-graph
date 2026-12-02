"""Retry policies with exchangelib's names: ``FaultTolerance(max_wait=3600)`` and ``FailFast()``.

exchangelib checks ``policy.fail_fast`` and gives up when a back-off would exceed ``max_wait``.
ewsgraph bounds the *total* time one ``send()`` spends waiting between its attempts by ``max_wait``.

Without ``Retry-After`` the wait before retry ``n`` (0-based) is drawn from
``[d / 2, d]`` where ``d = min(backoff_cap, backoff_base * 2 ** n)`` ("equal jitter"): it never drops
to zero, so a throttled mailbox is not hammered, and parallel clients spread out.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

__all__ = ["DEFAULT_MAX_WAIT", "FailFast", "FaultTolerance", "RetryPolicy", "backoff_delay", "resolve_policy"]

# Total wait for a transport built without an explicit retry_policy (see HttpTransport docstring).
DEFAULT_MAX_WAIT = 60.0


class RetryPolicy:
    """Base class (same name as in exchangelib). Subclasses set ``fail_fast`` and ``max_wait``."""

    fail_fast: bool = True
    max_wait: float = 0
    backoff_base: float = 2.0
    backoff_cap: float = 60.0

    def __repr__(self) -> str:
        return f"{type(self).__name__}()"


class FailFast(RetryPolicy):
    """Fail on the first throttling or server error. A 401 still refreshes the token once."""

    fail_fast = True
    max_wait = 0


class FaultTolerance(RetryPolicy):
    """Retry throttling and transient errors, waiting at most ``max_wait`` seconds in total per call.

    ``backoff_base`` / ``backoff_cap`` (ewsgraph extensions, keyword-only) shape the exponential
    back-off used when Graph sends no ``Retry-After``.
    """

    fail_fast = False

    def __init__(
        self, max_wait: float = 3600, *, backoff_base: float | None = None, backoff_cap: float | None = None
    ):
        if max_wait < 0:
            raise ValueError("max_wait must be >= 0")
        self.max_wait = max_wait
        if backoff_base is not None:
            if backoff_base <= 0:
                raise ValueError("backoff_base must be > 0")
            self.backoff_base = backoff_base
        if backoff_cap is not None:
            if backoff_cap <= 0:
                raise ValueError("backoff_cap must be > 0")
            self.backoff_cap = backoff_cap

    def __repr__(self) -> str:
        return f"FaultTolerance(max_wait={self.max_wait!r})"


def backoff_delay(retry: int, *, base: float, cap: float, rng: Callable[[], float]) -> float:
    """Wait before retry number ``retry`` (0-based) when Graph gave no Retry-After.

    ``rng`` returns a float in [0, 1); the result lies in ``[d / 2, d]`` with
    ``d = min(cap, base * 2 ** retry)``.
    """
    ceiling = min(cap, base * (2 ** min(retry, 62)))
    return ceiling / 2 + ceiling / 2 * rng()


def resolve_policy(policy: Any) -> tuple[Any, bool, float, float, float]:
    """Normalise a policy into ``(policy, fail_fast, max_wait, backoff_base, backoff_cap)``.

    ``None`` gives the ewsgraph default ``FaultTolerance(DEFAULT_MAX_WAIT)``. Objects that are not
    ewsgraph policies are duck-typed (``fail_fast`` / ``max_wait``), so an
    ``exchangelib.protocol.FaultTolerance`` left over after the import swap still behaves as intended.
    """
    if policy is None:
        policy = FaultTolerance(max_wait=DEFAULT_MAX_WAIT)
    max_wait = float(getattr(policy, "max_wait", 0) or 0)
    fail_fast = getattr(policy, "fail_fast", None)
    if fail_fast is None:
        fail_fast = max_wait <= 0
    base = float(getattr(policy, "backoff_base", RetryPolicy.backoff_base))
    cap = float(getattr(policy, "backoff_cap", RetryPolicy.backoff_cap))
    return policy, bool(fail_fast), max_wait, base, cap
