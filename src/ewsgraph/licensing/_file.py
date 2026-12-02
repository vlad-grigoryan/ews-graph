"""The license file: what ``ewsgraph activate`` recorded, read by the runtime check.

Where: EWSGRAPH_LICENSE_FILE if set (a container can mount one), else the user's config folder:
%APPDATA%\\ewsgraph\\license.json on Windows, ~/Library/Application Support/ewsgraph/license.json on
macOS, $XDG_CONFIG_HOME/ewsgraph/license.json (~/.config/...) elsewhere. It holds the license key,
so it is written readable by its owner only, through a temporary file and a rename.
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
from pathlib import Path
from typing import Any

ENV_FILE = "EWSGRAPH_LICENSE_FILE"
VERSION = 1


def path() -> Path:
    configured = os.environ.get(ENV_FILE)
    if configured:
        return Path(configured).expanduser()
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config")
    return base / "ewsgraph" / "license.json"


def load() -> dict[str, Any] | None:
    target = path()
    try:
        data = json.loads(target.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return None
    except (OSError, ValueError) as exc:
        raise ValueError(f"the license file {target} cannot be read ({type(exc).__name__})") from exc
    if not isinstance(data, dict) or data.get("version") != VERSION:
        raise ValueError(f"the license file {target} is not one ewsgraph wrote")
    return data


def save(record: dict[str, Any]) -> Path:
    target = path()
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=".license-", dir=target.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump({"version": VERSION, **record}, handle, indent=2, sort_keys=True)
        os.chmod(temporary, 0o600)
        os.replace(temporary, target)
    except BaseException:
        Path(temporary).unlink(missing_ok=True)
        raise
    return target


def remove() -> bool:
    try:
        path().unlink()
    except FileNotFoundError:
        return False
    return True
