"""ewsgraph's license key, checked softly (PLAN.md, "Лицензия и цена").

ewsgraph is free for personal and noncommercial use and for work on open-source projects that depend on
it (LICENSE.md, LICENSE-EXCEPTION.md); other business use needs a license. The check never stops
the library: without a key, without network, with an expired key, everything works, and one
LicenseWarning per process says what is wrong and what to do.

    ewsgraph activate KEY --tenant TENANT   # a bought key, for the tenant the app works in
    ewsgraph activate --personal            # personal, noncommercial or open-source-project use
    ewsgraph activate --status              # what is recorded
    ewsgraph activate --deactivate          # free the activation (another tenant or machine)

The first Account of a process reads the license file (ewsgraph.licensing._file):

- no file: a LicenseWarning (how to activate, or to record personal use);
- a key recorded more than REVALIDATE_AFTER ago: one validate request to Polar (TIMEOUT seconds at
  most); its answer is recorded, a network failure only warns and keeps the old answer;
- a key that is not granted (revoked, disabled, unknown) or whose license has expired: a LicenseWarning;
- an Account whose tenant differs from the one activated (both GUIDs, or both domains): a
  LicenseWarning, since a Single App license covers one tenant.

Polar receives the key, the activation id if the license has activations and, at activation, the
tenant given to ``ewsgraph activate`` (as the activation's label, only when activations are on):
nothing about mailboxes, messages or people. Polar's answer also names the buyer; the license file
does not keep that. ``warnings.filterwarnings("ignore", category=LicenseWarning)`` silences the check.
"""

from __future__ import annotations

import datetime as dt
import re
import threading
import warnings
from typing import Any

from . import _file
from ._api import LicenseAPI, LicenseServiceError, foreign_product, refusal

__all__ = ["LicenseWarning", "check", "status"]

REVALIDATE_AFTER = dt.timedelta(days=30)
TIMEOUT = 5.0  # seconds for the runtime validate request
# where a license is bought: Polar's checkout link "ewsgraph" (Single App and Organization)
BUY_URL = "https://buy.polar.sh/polar_cl_TIRL3JWNU1LEx8rZI8u1kxKLW1XRXHib1zgYj1b6hAK"
GRANTED = "granted"  # Polar's status of a key that is in force
_GUID = re.compile(r"[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}", re.IGNORECASE)

_checked = False
_lock = threading.Lock()


class LicenseWarning(UserWarning):
    """No license is recorded, or the recorded one does not cover this use (the library still works)."""


NO_LICENSE = (
    "ewsgraph: no license is recorded on this machine. ewsgraph is free for personal and noncommercial "
    "use and for work on open-source projects that depend on it (LICENSE-EXCEPTION.md): record that with "
    "`ewsgraph activate --personal`. Other business use needs a license (see {buy}): then run "
    "`ewsgraph activate KEY --tenant TENANT`. ewsgraph works the same either way."
)


def _now() -> dt.datetime:
    return dt.datetime.now(dt.timezone.utc)


def _iso(when: dt.datetime) -> str:
    return when.astimezone(dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def _parse(value: Any) -> dt.datetime | None:
    if not value:
        return None
    try:
        return dt.datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None


def status() -> dict[str, Any] | None:
    """The recorded license, without its key (for ``ewsgraph activate --status``), or None."""
    record = _file.load()
    if record is None:
        return None
    shown = {k: v for k, v in record.items() if k != "key"}
    if record.get("key"):
        shown["key"] = mask(record["key"])
    return shown


def mask(key: str) -> str:
    return "…" + key[-4:] if len(key) > 4 else "…"


def record_answer(
    key: str,
    tenant: str,
    key_body: dict[str, Any],
    activation_id: str | None = None,
    now: dt.datetime | None = None,
) -> dict[str, Any]:
    """The license file's record of a successful activation: Polar's key fields, not the buyer."""
    when = _iso(now or _now())
    return {
        "use": "license",
        "key": key,
        "tenant": tenant,
        "activation_id": activation_id,
        "status": key_body.get("status"),
        "license_expires_at": key_body.get("expires_at"),
        "benefit_id": key_body.get("benefit_id"),
        "activated_at": when,
        "validated_at": when,
    }


def check(account: Any = None, *, api: LicenseAPI | None = None, now: dt.datetime | None = None) -> None:
    """The runtime check, once per process (see the module docstring). Never raises."""
    global _checked
    with _lock:
        if _checked:
            return
        _checked = True
    try:
        problem = _check(account, api, now or _now())
    except Exception as exc:  # the check must never break the library
        problem = f"ewsgraph could not check its license ({exc}); ewsgraph works the same."
    if problem:
        warnings.warn(problem, LicenseWarning, stacklevel=3)


def _check(account: Any, api: LicenseAPI | None, now: dt.datetime) -> str | None:
    record = _file.load()
    if record is None:
        return NO_LICENSE.format(buy=BUY_URL)
    if record.get("use") == "personal":
        return None
    validated = _parse(record.get("validated_at"))
    if validated is None or now - validated > REVALIDATE_AFTER:
        try:
            code, body = (api or LicenseAPI(timeout=TIMEOUT)).validate(
                record["key"], record.get("activation_id")
            )
        except LicenseServiceError as exc:
            return (
                f"ewsgraph could not check its license again ({exc}); ewsgraph works the same and tries "
                "again on the next start."
            )
        record["validated_at"] = _iso(now)
        if code == 200:
            record["status"] = body.get("status")
            record["license_expires_at"] = body.get("expires_at")
            record.pop("error", None)
        else:
            record["status"] = "invalid"
            record["error"] = refusal(code, body)
        _file.save(record)
    if record.get("status") != GRANTED:
        reason = record.get("error") or f"the key is {record.get('status')}"
        return f"ewsgraph: the recorded license does not cover this use: {reason}. See {BUY_URL}."
    expires = _parse(record.get("license_expires_at"))
    if expires is not None and expires < now:
        return f"ewsgraph: the license expired on {expires.date()}. See {BUY_URL}."
    mismatch = _other_tenant(account, record.get("tenant"))
    if mismatch:
        return mismatch
    return None


def _other_tenant(account: Any, licensed: Any) -> str | None:
    tenant = getattr(getattr(getattr(account, "config", None), "credentials", None), "tenant_id", None)
    if not isinstance(tenant, str) or not isinstance(licensed, str):
        return None
    if bool(_GUID.fullmatch(tenant)) != bool(_GUID.fullmatch(licensed)):
        return None  # a GUID against a domain: cannot tell here
    if tenant.lower() != licensed.lower():
        return (
            f"ewsgraph: the license is activated for tenant {licensed}, this account is in {tenant}: "
            "a Single App license covers one tenant."
        )
    return None


def activate(key: str, tenant: str, api: LicenseAPI | None = None) -> tuple[bool, str]:
    """``ewsgraph activate KEY --tenant TENANT``: (done, message). Raises LicenseServiceError.

    validate first: it says whose key this is and whether its benefit limits activations, so a key of
    another product is refused before an activation is used up. With a limit, activate (label = the
    tenant) and keep the activation id; without one, the validated key is all there is to record.
    """
    api = api or LicenseAPI()
    code, key_body = api.validate(key)
    if code != 200:
        return False, f"Polar did not accept the key: {refusal(code, key_body)}."
    foreign = foreign_product(key_body)
    if foreign:
        return False, f"This is not an ewsgraph license key: {foreign}."
    if key_body.get("status") != GRANTED:
        return False, f"The key is {key_body.get('status')}: it does not license ewsgraph now."
    activation_id = None
    if key_body.get("limit_activations"):
        code, activation = api.activate(key, tenant)
        if code != 200:
            return False, f"Polar did not activate the key: {refusal(code, activation)}."
        activation_id = activation.get("id")
        key_body = activation.get("license_key") or key_body
    where = _file.save(record_answer(key, tenant, key_body, activation_id))
    return True, f"Activated for tenant {tenant}: ewsgraph license. Recorded in {where}."


def deactivate(api: LicenseAPI | None = None) -> tuple[bool, str]:
    """``ewsgraph activate --deactivate``: free the activation (if any) and remove the license file."""
    record = _file.load()
    if record is None:
        return False, "No license is recorded on this machine."
    if record.get("use") == "license" and record.get("key") and record.get("activation_id"):
        code, body = (api or LicenseAPI()).deactivate(record["key"], record["activation_id"])
        if code not in (200, 204, 404):  # 404: the activation is already gone
            return False, f"Polar did not deactivate the key: {refusal(code, body)}."
    _file.remove()
    return True, "Deactivated: the activation is free again, and the license file is removed."


def personal() -> str:
    """``ewsgraph activate --personal``: record personal, noncommercial or open-source-project use."""
    where = _file.save({"use": "personal", "recorded_at": _iso(_now())})
    return (f"Recorded personal, noncommercial or open-source-project use in {where}: no license warning "
            "from now on.")
