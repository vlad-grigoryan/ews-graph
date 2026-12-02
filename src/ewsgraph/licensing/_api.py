"""Polar's license key API: validate, activate and deactivate a key (no API token needed).

https://polar.sh/docs/features/benefits/license-keys: POST
https://api.polar.sh/v1/customer-portal/license-keys/{validate,activate,deactivate} with a JSON body that
names the organization, so a key of another Polar organization is not found (404). validate answers the
key itself: status granted, revoked or disabled, expires_at, limit_activations, and benefit_id, the
license benefit of the product, checked here (a Nixel key of the same organization must not unlock
ewsgraph). activate creates an activation (label = the tenant) and is only needed when the benefit
limits activations; deactivate answers 204. Refusals are 4xx with the reason in "detail".
"""

from __future__ import annotations

from typing import Any

import httpx

URL = "https://api.polar.sh/v1/customer-portal/license-keys/"
TIMEOUT = 10.0  # seconds; the runtime check passes a shorter one

# ewsgraph's organization and license benefit at Polar: a key of any other organization is not found, a
# key of another product of the organization is refused. tests/licensing refuses a release without them.
ORGANIZATION_ID = "2878e412-8010-4477-b264-600372ea492d"  # SD Software (polar.sh/sdsoftware)
BENEFIT_IDS: frozenset[str] = frozenset({"33878a26-939f-46dd-926b-fbb0581e278c"})  # "ewsgraph license key"


class LicenseServiceError(Exception):
    """Polar could not be reached or did not answer as its API says."""


class LicenseAPI:
    def __init__(self, http_client: httpx.Client | None = None, timeout: float = TIMEOUT):
        self._http = http_client
        self._timeout = timeout

    def _post(self, action: str, fields: dict[str, Any]) -> tuple[int, dict[str, Any]]:
        """(HTTP status, body): 200 with the answer, 204 with {}, or 4xx with Polar's reason."""
        client = self._http or httpx.Client(timeout=self._timeout)
        try:
            response = client.post(
                URL + action,
                json={**fields, "organization_id": ORGANIZATION_ID},
                headers={"Accept": "application/json"},
            )
        except httpx.HTTPError as exc:
            raise LicenseServiceError(f"Polar could not be reached: {type(exc).__name__}") from exc
        finally:
            if self._http is None:
                client.close()
        if response.status_code == 204:
            return 204, {}
        try:
            body = response.json()
        except ValueError:
            body = None
        if not isinstance(body, dict) or response.status_code >= 500 or response.status_code < 200:
            raise LicenseServiceError(f"Polar answered HTTP {response.status_code}")
        return response.status_code, body

    def validate(self, key: str, activation_id: str | None = None) -> tuple[int, dict[str, Any]]:
        fields: dict[str, Any] = {"key": key}
        if activation_id:
            fields["activation_id"] = activation_id
        return self._post("validate", fields)

    def activate(self, key: str, label: str) -> tuple[int, dict[str, Any]]:
        return self._post("activate", {"key": key, "label": label})

    def deactivate(self, key: str, activation_id: str) -> tuple[int, dict[str, Any]]:
        return self._post("deactivate", {"key": key, "activation_id": activation_id})


def refusal(status: int, body: dict[str, Any]) -> str:
    """Why Polar said no, in words."""
    if status == 404:
        return "Polar does not know this key (it is not an SD Software key, or its activation is gone)"
    detail = body.get("detail")
    if isinstance(detail, list):  # 422: a list of field errors
        return "the key is not in the form Polar expects"
    return str(detail or body.get("error") or f"HTTP {status}")


def foreign_product(key_body: dict[str, Any]) -> str | None:
    """Why the key is not an ewsgraph key, or None when it is."""
    if BENEFIT_IDS and key_body.get("benefit_id") not in BENEFIT_IDS:
        return "this key is for another SD Software product"
    return None
