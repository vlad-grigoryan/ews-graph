"""Access to the shared spec/ data (also read by the future npm package). Wave 0, integrator-owned.

In a wheel, spec/ is shipped as ewsgraph/_spec; in a checkout it is <repo>/spec.
"""

from __future__ import annotations

import json
from functools import cache
from pathlib import Path
from typing import Any


def spec_root() -> Path:
    packaged = Path(__file__).parent / "_spec"
    if packaged.is_dir():
        return packaged
    repo = Path(__file__).resolve().parents[2] / "spec"
    if repo.is_dir():
        return repo
    raise FileNotFoundError("spec/ directory not found (neither packaged nor in the checkout)")


@cache
def load_json(relpath: str) -> Any:
    """Load spec/<relpath>, e.g. load_json("fields/message.json")."""
    with open(spec_root() / relpath, encoding="utf-8") as fh:
        return json.load(fh)
