import json

import pytest
from tools.record.record import RecordingTransport, record_calls
from tools.record.scrub import Scrubber, assert_clean

from ewsgraph.contracts import GraphRequest, GraphResponse, Transport
from ewsgraph.errors import ErrorServerBusy, from_response


def test_scrubs_graph_payload_and_stable_relationships():
    scrubber = Scrubber()
    payload = {"value": [{"id": "AAMkREAL123=", "parentFolderId": "folder-real",
        "changeKey": "CQAAreal=", "subject": "Private subject", "body": {"contentType": "html",
        "content": "Hello Alice"}, "from": {"emailAddress": {"name": "Alice Smith",
        "address": "alice@corp.test"}}, "internetMessageId": "<real@corp.test>",
        "attachments": [{"id": "AAMkREAL123=", "name": "secret.pdf", "contentBytes": "c2VjcmV0"}]}],
        "@odata.nextLink": "https://graph.microsoft.com/v1.0/users/alice%40corp.test/messages?$skiptoken=secret",
        "error": {"code": "ErrorItemNotFound", "message": "alice@corp.test is missing",
                  "innerError": {"request-id": "12345678-1234-1234-1234-123456789abc"}}}
    result = scrubber.scrub(payload)
    item = result["value"][0]
    assert item["id"] == item["attachments"][0]["id"]
    assert item["from"]["emailAddress"] == {"name": "User 1", "address": "user1@example.com"}
    assert item["internetMessageId"] == "<msg1@example.com>"
    assert item["body"]["content"] == "<redacted>"
    assert "?$" not in result["@odata.nextLink"]
    assert "secret" not in json.dumps(result).lower()
    assert scrubber.scrub(payload) == result
    assert_clean(result)


def test_fail_closed_on_encoded_addresses_and_guids():
    for value in ["alice%40corp.test", "12345678-1234-1234-1234-123456789abc"]:
        with pytest.raises(ValueError):
            assert_clean({"data": value})
    assert_clean("user1@example.com 00000000-0000-0000-0000-000000000000")


class Fake:
    def __init__(self, results):
        self.results = iter(results)
        self.requests = []

    def send(self, request):
        self.requests.append(request)
        result = next(self.results)
        if isinstance(result, Exception):
            raise result
        return result


def test_records_responses_and_errors_without_changing_them(tmp_path):
    response = GraphResponse(200, json={"value": [{"id": "real-id", "subject": "secret"}]})
    error = from_response(404, {}, {"error": {"code": "NotFound", "message": "alice@corp.test"}})
    fake = Fake([response, error])
    transport = RecordingTransport(fake, tmp_path)
    assert isinstance(transport, Transport)
    req = GraphRequest("GET", "/users/alice@corp.test/messages", {"$filter": "from eq 'alice@corp.test'"})
    assert transport.send(req) is response
    transport.name = "not_found"
    with pytest.raises(type(error)) as caught:
        transport.send(req)
    assert caught.value is error
    data = json.loads((tmp_path / "live_not_found.json").read_text())
    assert data["status"] == 404
    assert data["request"]["params"]["$filter"] == "<redacted>"
    assert "alice@corp.test" not in json.dumps(data)


def test_fixed_calls_follow_nextlink_and_record_429(tmp_path):
    link = "https://graph.microsoft.com/v1.0/users/a@corp.test/messages?$skiptoken=abc"
    fake = Fake([GraphResponse(200, json={"value": [], "@odata.nextLink": link}),
                 GraphResponse(200, json={"value": []}),
                 GraphResponse(200, json={"value": [{"id": "real/id"}]}),
                 GraphResponse(200, json={"value": []}),
                 from_response(404, {}, {"error": {"code": "NotFound"}}),
                 from_response(400, {}, {"error": {"code": "BadRequest"}})])
    transport = RecordingTransport(fake, tmp_path)
    assert record_calls(transport, "a@corp.test", "/users/a@corp.test") == []
    assert fake.requests[1].path == link
    assert "real%2Fid/attachments" in fake.requests[3].path
    assert json.loads((tmp_path / "live_bad_filter.json").read_text())["status"] == 400
    error = from_response(429, {}, {"error": {"code": "TooManyRequests"}})
    throttled = RecordingTransport(Fake([error]), tmp_path)
    with pytest.raises(ErrorServerBusy):
        throttled.send(GraphRequest("GET", "/me/messages"))
    assert json.loads((tmp_path / "live_throttling.json").read_text())["status"] == 429
