"""The exchangelib vs ewsgraph comparison against the real tenant (PLAN.md "План тестов" 5).

    .venv/bin/pytest -m live tests/tools_compare -s

Skips without a live configuration, without EWSGRAPH_EWS_ENABLED=1, without exchangelib, and after
EWS is switched off (1 April 2027). Read-only: it creates, changes and deletes nothing. A failure
prints the full diff report; every [DIFF] is a drop-in gap to fix or document.
"""

import datetime as dt
import io

import pytest
from tools.compare_ews.compare import EWS_SHUTDOWN, main

from ewsgraph.testing.live import load_live_config

pytestmark = pytest.mark.live


def test_exchangelib_and_ewsgraph_see_the_same_mailbox():
    config = load_live_config()
    if config is None:
        pytest.skip("no live configuration (EWSGRAPH_LIVE=1 and the values in .env.live)")
    if not config.ews_enabled:
        pytest.skip("EWSGRAPH_EWS_ENABLED is not 1: EWS is not on for this tenant/app")
    if dt.date.today() >= EWS_SHUTDOWN:
        pytest.skip(f"EWS in Exchange Online was switched off on {EWS_SHUTDOWN}")
    pytest.importorskip("exchangelib")
    out, err = io.StringIO(), io.StringIO()
    code = main([], out=out, err=err)
    print(out.getvalue())
    assert code == 0, f"exit {code}\n{out.getvalue()}\n{err.getvalue()}"
