"""exchangelib's Version and Build (exchangelib.version), so scripts that pin a server version still run.

Graph has one API version for every tenant, so Configuration(version=...) is accepted and ignored.
The build numbers are exchangelib's.
"""

from __future__ import annotations

from dataclasses import dataclass
from functools import total_ordering
from typing import Any


@total_ordering
@dataclass(frozen=True)
class Build:
    major_version: int
    minor_version: int
    major_build: int = 0
    minor_build: int = 0

    def _key(self) -> tuple[int, int, int, int]:
        return (self.major_version, self.minor_version, self.major_build, self.minor_build)

    def __lt__(self, other: Any) -> bool:
        if not isinstance(other, Build):
            return NotImplemented
        return self._key() < other._key()

    def __str__(self) -> str:
        return ".".join(str(n) for n in self._key())


@dataclass(frozen=True)
class Version:
    build: Build | None
    api_version: str | None = None


EXCHANGE_2007 = Build(8, 0)
EXCHANGE_2007_SP1 = Build(8, 1)
EXCHANGE_2007_SP2 = Build(8, 2)
EXCHANGE_2007_SP3 = Build(8, 3)
EXCHANGE_2010 = Build(14, 0)
EXCHANGE_2010_SP1 = Build(14, 1)
EXCHANGE_2010_SP2 = Build(14, 2)
EXCHANGE_2010_SP3 = Build(14, 3)
EXCHANGE_2013 = Build(15, 0)
EXCHANGE_2013_SP1 = Build(15, 0, 847)
EXCHANGE_2015 = Build(15, 20)
EXCHANGE_2015_SP1 = Build(15, 20)
EXCHANGE_2016 = Build(15, 1)
EXCHANGE_2019 = Build(15, 2)
EXCHANGE_O365 = Build(15, 20)
