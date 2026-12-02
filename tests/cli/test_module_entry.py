"""`python -m ewsgraph.cli` must start the CLI: tools/tenant/check_env.py --doctor launches doctor that way.

The check_env tests replace the subprocess runner, so only a real subprocess catches a missing __main__.py
(it did: the first live run failed with "'ewsgraph.cli' is a package and cannot be directly executed").
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

SRC = Path(__file__).resolve().parents[2] / "src"


def test_python_dash_m_runs_the_cli():
    env = {**os.environ, "PYTHONPATH": str(SRC) + os.pathsep + os.environ.get("PYTHONPATH", "")}
    result = subprocess.run([sys.executable, "-m", "ewsgraph.cli", "doctor", "--help"],
                            capture_output=True, text=True, env=env, timeout=60)
    assert result.returncode == 0, result.stderr
    assert "--tenant-id" in result.stdout
