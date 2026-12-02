import os
import sys
from pathlib import Path

import pytest

# tools/ is not a package on the pytest path; import it as tools.compare_ews (same as tests/tools_record)
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))


@pytest.fixture
def clean_env(monkeypatch):
    """No EWSGRAPH_* variable from the developer's shell leaks into a test."""
    for key in list(os.environ):
        if key.startswith("EWSGRAPH_"):
            monkeypatch.delenv(key, raising=False)
