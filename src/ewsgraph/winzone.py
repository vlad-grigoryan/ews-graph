"""exchangelib.winzone's maps between Windows time zone names and IANA names.

MS_TIMEZONE_TO_IANA_MAP is the map EWSTimeZone.from_ms_id() reads, the same object: a script that
adds a name to it (``MS_TIMEZONE_TO_IANA_MAP["Customized Time Zone"] = "Europe/Budapest"``) changes
how ewsgraph reads that zone, as in exchangelib. IANA_TO_MS_TIMEZONE_MAP holds the main IANA zone of
each Windows zone, as (Windows name, "001"); exchangelib's also lists every other IANA zone of a
territory.
"""

from __future__ import annotations

from .fields._timezones import WINDOWS_TO_IANA

MS_TIMEZONE_TO_IANA_MAP = WINDOWS_TO_IANA
IANA_TO_MS_TIMEZONE_MAP = {iana: (windows, "001") for windows, iana in WINDOWS_TO_IANA.items()}

__all__ = ["IANA_TO_MS_TIMEZONE_MAP", "MS_TIMEZONE_TO_IANA_MAP"]
