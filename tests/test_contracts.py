"""Wave 0 contract tests. Integrator-owned."""

import warnings

import pytest

from ewsgraph import DELEGATE, IMPERSONATION, Account, Configuration, errors
from ewsgraph.contracts import GraphRequest
from ewsgraph.testing import MockTransport
from ewsgraph.testing.fixtures import make_account


@pytest.mark.parametrize(
    "status,cls",
    [(400, errors.ErrorInvalidRequest), (401, errors.UnauthorizedError),
     (403, errors.ErrorAccessDenied), (404, errors.ErrorItemNotFound),
     (429, errors.ErrorServerBusy), (503, errors.ErrorServerBusy),
     (504, errors.ErrorTimeoutExpired), (500, errors.ErrorInternalServerError),
     (409, errors.GraphHTTPError)],
)
def test_from_response_maps_status(status, cls):
    exc = errors.from_response(status, {}, None)
    assert type(exc) is cls
    assert isinstance(exc, errors.TransportError) and isinstance(exc, errors.EWSError)
    assert exc.status == status


def test_from_response_reads_graph_error_body_and_retry_after():
    body = {"error": {"code": "ApplicationThrottled", "message": "Too many",
                      "innerError": {"request-id": "abc"}}}
    exc = errors.from_response(429, {"Retry-After": "7"}, body)
    assert exc.code == "ApplicationThrottled" and exc.request_id == "abc"
    assert exc.back_off == 7.0
    assert "ApplicationThrottled" in str(exc)


def test_unsupported_feature_carries_reason_and_replacement():
    exc = errors.UnsupportedField("Message", "foo", reason="no Graph property", replacement="bar")
    assert isinstance(exc, errors.EwsGraphError)
    assert exc.replacement == "bar" and "bar" in str(exc)


def test_paginate_follows_next_link_verbatim_and_honours_limit():
    t = MockTransport()
    next_link = "https://graph.microsoft.com/v1.0/users/u@x.com/messages?%24skiptoken=Z"
    t.add({"value": [{"id": 1}, {"id": 2}], "@odata.nextLink": next_link})
    t.add({"value": [{"id": 3}, {"id": 4}]})
    req = GraphRequest("GET", "/users/u@x.com/messages", params={"$top": "2"}, mailbox="u@x.com")
    assert [i["id"] for i in t.paginate(req)] == [1, 2, 3, 4]
    assert t.requests[1].path == next_link and dict(t.requests[1].params) == {}
    assert t.requests[1].mailbox == "u@x.com"

    t2 = MockTransport().add({"value": [{"id": 1}, {"id": 2}], "@odata.nextLink": next_link})
    assert [i["id"] for i in t2.paginate(req, limit=2)] == [1, 2]
    assert len(t2.requests) == 1  # no extra page fetched


def test_mock_transport_raises_mapped_errors():
    t = MockTransport().add({"error": {"code": "ErrorAccessDenied"}}, status=403)
    with pytest.raises(errors.ErrorAccessDenied):
        t.send(GraphRequest("GET", "/x"))


def test_account_shell():
    acc = make_account(MockTransport())
    assert acc.mailbox_path == "/users/user@example.com"
    assert acc.inbox.collection_path == "/users/user@example.com/mailFolders/inbox/messages"
    assert acc.trash.well_known_name == "deleteditems"
    with pytest.raises(ValueError):
        Account("not-an-address", config=acc.config)
    with warnings.catch_warnings(record=True) as w:
        warnings.simplefilter("always")
        Account("a@b.com", config=acc.config, autodiscover=True, access_type=IMPERSONATION)
    assert any("autodiscover" in str(x.message) for x in w)
    assert acc.access_type == DELEGATE


def test_configuration_clamps_max_connections():
    with pytest.warns(UserWarning):
        c = Configuration(credentials=object(), max_connections=10, server="outlook.office365.com")
    assert c.max_connections == 4


def test_credentials_basic_auth_rejected():
    from ewsgraph import Credentials

    with pytest.raises(errors.UnsupportedCredentials):
        Credentials("user@x.com", "pwd")


def test_mailbox_path_encodes_hash_and_question_mark():
    acc = make_account(MockTransport())
    guest = Account("a_b.com#EXT#@t.onmicrosoft.com", config=acc.config)
    assert guest.mailbox_path == "/users/a_b.com%23EXT%23@t.onmicrosoft.com"
    assert Account("o'neil+x@b.com", config=acc.config).mailbox_path == "/users/o'neil+x@b.com"


def test_top_level_exports_wave2():
    import ewsgraph

    for name in ("Folder", "FolderCollection", "FileAttachment", "ItemAttachment", "EWSDateTime", "Mailbox"):
        assert hasattr(ewsgraph, name), name
