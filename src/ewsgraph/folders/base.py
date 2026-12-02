"""exchangelib.folders.base names: ``from ewsgraph.folders.base import BaseFolder, Folder`` works."""

from __future__ import annotations

from . import BaseFolder, Folder
from .known import WellknownFolder

__all__ = ["BaseFolder", "Folder", "WellknownFolder"]
