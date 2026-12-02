"""Record a small, read-only Graph fixture set. Run: python -m tools.record.record."""
from __future__ import annotations

import json
from pathlib import Path
from urllib.parse import quote

from ewsgraph.contracts import BaseTransport, GraphRequest, GraphResponse, Transport
from ewsgraph.errors import GraphHTTPError, RateLimitError
from ewsgraph.testing.live import live_account, live_credentials, load_live_config
from ewsgraph.transport import HttpTransport
from ewsgraph.transport.retry import FailFast

from .scrub import Scrubber, assert_clean

ROOT = Path(__file__).resolve().parents[2]


class RecordingTransport(BaseTransport):
    """Record the final response or structured HTTP error and preserve transport behavior."""

    def __init__(self, inner: Transport, output: Path, scrubber: Scrubber | None = None):
        self.inner, self.output = inner, output
        self.scrubber = scrubber or Scrubber()
        self.name = "exchange"
        self.count = 0

    def send(self, request: GraphRequest) -> GraphResponse:
        try:
            response = self.inner.send(request)
        except (GraphHTTPError, RateLimitError) as exc:
            error = exc.last_error if isinstance(exc, RateLimitError) else exc
            if isinstance(error, GraphHTTPError):
                self._write(request, error.status, error.body)
            raise
        self._write(request, response.status, response.json)
        return response

    def _write(self, request: GraphRequest, status: int, body: object) -> None:
        self.count += 1
        name = "throttling" if status == 429 else self.name
        target = self.output / f"live_{name}.json"
        if target.exists():
            target = self.output / f"live_{name}_{self.count}.json"
        params = {k: (v if k in {"$top", "$select"} and
                      all(c.isalnum() or c in ",_" for c in v) else "<redacted>")
                  for k, v in request.params.items()}
        record = {"request": {"method": request.method.upper(),
                              "path": self.scrubber.scrub(request.path, "path"), "params": params},
                  "status": status, "response": self.scrubber.scrub(body)}
        assert_clean(record)
        self.output.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(record, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def record_calls(transport: RecordingTransport, mailbox: str, mailbox_path: str) -> list[str]:
    """Make fixed calls; return missing fixture labels without exposing server data."""
    missing: list[str] = []

    def call(name: str, path: str, params: dict[str, str] | None = None, *, expected: int = 200):
        transport.name = name
        try:
            response = transport.send(GraphRequest("GET", path, params=params or {}, mailbox=mailbox))
            if response.status != expected:
                missing.append(f"{name} (expected HTTP {expected})")
            return response
        except GraphHTTPError as exc:
            if exc.status == 429:
                raise
            if exc.status != expected:
                missing.append(f"{name} (expected HTTP {expected}, got {exc.status})")
            return None

    base = mailbox_path + "/mailFolders/inbox/messages"
    first = call("inbox_page_1", base, {"$top": "1"})
    body = first.json if first and isinstance(first.json, dict) else {}
    link = body.get("@odata.nextLink")
    if link:
        call("inbox_page_2", link)
    else:
        missing.append("inbox page 2 (at least two messages needed)")
    found = call("attachment_search", base, {"$filter": "hasAttachments eq true", "$top": "1"})
    data = found.json if found and isinstance(found.json, dict) else {}
    messages = data.get("value") or []
    if messages and messages[0].get("id"):
        call("attachments", base + "/" + quote(messages[0]["id"], safe="") + "/attachments")
    else:
        missing.append("attachments (an inbox message with an attachment is needed)")
    call("not_found", mailbox_path + "/mailFolders/inbox/messages/nonexistent-recording-id", expected=404)
    call("bad_filter", base, {"$filter": "this is not a valid filter !!!"}, expected=400)
    return missing


def main() -> int:
    config = load_live_config()
    if config is None:
        print("Live configuration is absent or incomplete; recording skipped.")
        return 0
    inner = None
    try:
        account = live_account(config)
        inner = HttpTransport(live_credentials(config), retry_policy=FailFast())
        recorder = RecordingTransport(inner, ROOT / "spec" / "responses")
        missing = record_calls(recorder, config.mailbox, account.mailbox_path)
        for item in missing:
            print("Missing fixture: " + item)
        return 1 if missing else 0
    except Exception:
        print("Recording stopped. Check tenant configuration and connectivity; no details printed.")
        return 1
    finally:
        if inner is not None:
            inner.close()


if __name__ == "__main__":
    raise SystemExit(main())
