from types import SimpleNamespace

import pytest

from ewsgraph import HTMLBody, Mailbox, Message
from ewsgraph.errors import (
    ErrorItemNotFound,
    GraphHTTPError,
    MissingPermission,
    RateLimitError,
    TransportError,
    UnsupportedFeature,
    mark_outcome_unknown,
)
from ewsgraph.folders import WellKnownFolder
from ewsgraph.testing import MockTransport


@pytest.fixture
def setup():
    transport = MockTransport()
    account = SimpleNamespace(
        transport=transport, mailbox_path="/users/me@example.com", primary_smtp_address="me@example.com"
    )
    account.trash = WellKnownFolder(account, "deleteditems")
    item = Message(account=account, id="old/id", changekey="oldkey", author="author@example.com")
    return item, transport, account


def test_reply_and_forward(setup):
    item, transport, _ = setup
    transport.add(status=202).add(status=202)
    assert item.reply(None, "Hello", cc_recipients=[Mailbox(name="C", email_address="c@x")]) is None
    req = transport.requests[0]
    assert (req.method, req.path, req.mailbox) == (
        "POST",
        "/users/me@example.com/messages/old-id/reply",
        "me@example.com",
    )
    assert req.json == {
        "comment": "Hello",
        "message": {
            "toRecipients": [{"emailAddress": {"address": "author@example.com"}}],
            "ccRecipients": [{"emailAddress": {"address": "c@x", "name": "C"}}],
        },
    }
    item.forward(None, "FYI", ["to@x"])
    assert transport.requests[1].path.endswith("/forward")
    assert transport.requests[1].json["message"]["toRecipients"][0]["emailAddress"]["address"] == "to@x"


@pytest.mark.parametrize("fully_loaded", [False, True])
def test_reply_all_recipients(setup, fully_loaded):
    item, transport, _ = setup
    if fully_loaded:
        item.to_recipients = ["me@example.com", "other@x"]
        item.cc_recipients = [Mailbox(email_address="ME@example.com"), "cc@x"]
    transport.add(status=202)
    item.reply_all(None, "hello")
    req = transport.requests[0]
    assert req.path.endswith("/replyAll")
    assert req.json == {"comment": "hello"}


def test_deferred_reply_all_edited_cc(setup):
    item, transport, _ = setup
    reply = item.create_reply_all(None, "hello")
    assert (reply.to_recipients, reply.cc_recipients, reply.bcc_recipients) == (None, None, None)
    reply.cc_recipients = ["cc@x"]
    transport.add(status=202)
    reply.send()
    assert transport.requests[0].json == {
        "comment": "hello", "message": {"ccRecipients": [{"emailAddress": {"address": "cc@x"}}]}
    }


def test_deferred_reply_in_place_recipient_edit(setup):
    item, transport, _ = setup
    reply = item.create_reply(None, "hello", cc_recipients=["first@x"])
    reply.cc_recipients.append("second@x")
    transport.add(status=202)
    reply.send()
    assert transport.requests[0].json["message"]["ccRecipients"] == [
        {"emailAddress": {"address": "first@x"}}, {"emailAddress": {"address": "second@x"}}
    ]


@pytest.mark.parametrize("status", [400, 403, 408, 500])
def test_draft_patch_failure_cleanup(setup, status):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add(status=status)
    transport.add(status=500)
    with pytest.raises(GraphHTTPError) as error:
        item.reply("subject", "hello")
    assert error.value.status == status
    assert [request.method for request in transport.requests] == ["POST", "PATCH", "DELETE"]


def test_ambiguous_patch_failure_deletes_draft(setup, monkeypatch):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add(status=204)
    original = transport.send
    failure = TransportError("connection lost")

    def send(request):
        if request.method == "PATCH":
            raise failure
        return original(request)

    monkeypatch.setattr(transport, "send", send)
    with pytest.raises(TransportError) as error:
        item.reply("subject", "hello")
    assert error.value is failure
    assert [request.method for request in transport.requests] == ["POST", "DELETE"]


@pytest.mark.parametrize("action", ["reply", "reply_all", "forward"])
def test_draft_send_refusal_deletes_draft(setup, action):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add().add(status=403).add(status=500)
    args = ("subject", "hello", ["to@x"]) if action == "forward" else ("subject", "hello")
    with pytest.raises(MissingPermission) as error:
        getattr(item, action)(*args)
    assert error.value.status == 403
    assert error.value.required == ("Mail.Send",)
    assert [request.method for request in transport.requests] == ["POST", "PATCH", "POST", "DELETE"]


def test_draft_send_unknown_http_keeps_draft(setup, monkeypatch):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add()
    original = transport.send
    failure = mark_outcome_unknown(GraphHTTPError("unavailable", status=503))

    def send(request):
        if request.path.endswith("/send"):
            raise failure
        return original(request)

    monkeypatch.setattr(transport, "send", send)
    with pytest.raises(GraphHTTPError) as error:
        item.reply("subject", "hello")
    assert error.value is failure
    assert [request.method for request in transport.requests] == ["POST", "PATCH"]


def test_unknown_permission_error_keeps_draft(setup, monkeypatch):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add()
    original = transport.send
    from ewsgraph.errors import ErrorAccessDenied

    failure = mark_outcome_unknown(ErrorAccessDenied("unknown", status=403))

    def send(request):
        if request.path.endswith("/send"):
            raise failure
        return original(request)

    monkeypatch.setattr(transport, "send", send)
    with pytest.raises(MissingPermission) as error:
        item.reply("subject", "hello")
    assert error.value.outcome_unknown
    assert error.value.__cause__ is failure
    assert [request.method for request in transport.requests] == ["POST", "PATCH"]


def test_missing_draft_body_cleans_up(setup):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add(status=204)
    with pytest.raises(ValueError, match="draft body"):
        item.reply(None, HTMLBody("hello"))
    assert [request.method for request in transport.requests] == ["POST", "DELETE"]


def test_permission_message_redacts_url_query(setup):
    item, transport, _ = setup
    transport.add({"error": {"message": "See https://example.com/path?secret=token"}}, status=403)
    with pytest.raises(MissingPermission) as error:
        item.reply(None, "hello")
    assert "https://example.com/path?<redacted>" in str(error.value)
    assert "secret=token" not in str(error.value)


def test_send_failure_keeps_draft(setup, monkeypatch):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add()
    original = transport.send
    failure = TransportError("connection lost")

    def send(request):
        if request.path.endswith("/send"):
            raise failure
        return original(request)

    monkeypatch.setattr(transport, "send", send)
    with pytest.raises(TransportError) as error:
        item.reply("subject", "hello")
    assert error.value is failure
    assert [request.method for request in transport.requests] == ["POST", "PATCH"]


@pytest.mark.parametrize(
    "failure,delete",
    [
        (RateLimitError("limited", last_error=GraphHTTPError("429", status=429)), True),
        (
            RateLimitError("limited", last_error=mark_outcome_unknown(GraphHTTPError("429", status=429))),
            False,
        ),
        (
            mark_outcome_unknown(RateLimitError("limited", last_error=GraphHTTPError("429", status=429))),
            False,
        ),
        (RateLimitError("limited", last_error=GraphHTTPError("503", status=503)), False),
        (GraphHTTPError("timeout", status=408), False),
        (GraphHTTPError("server error", status=500), False),
        (RuntimeError("unexpected"), False),
    ],
)
def test_draft_send_cleanup_requires_definite_refusal(setup, monkeypatch, failure, delete):
    item, transport, _ = setup
    transport.add({"id": "draft"}).add().add(status=204)
    original = transport.send

    def send(request):
        if request.path.endswith("/send"):
            raise failure
        return original(request)

    monkeypatch.setattr(transport, "send", send)
    with pytest.raises(type(failure)) as error:
        item.reply("subject", "hello")
    assert error.value is failure
    expected = ["POST", "PATCH"] + (["DELETE"] if delete else [])
    assert [request.method for request in transport.requests] == expected


@pytest.mark.parametrize("action", ["reply", "reply_all", "forward"])
@pytest.mark.parametrize("missing_id", [False, True])
def test_draft_creation_unknown_warns_before_retry(setup, monkeypatch, action, missing_id):
    item, transport, _ = setup
    failure = mark_outcome_unknown(TransportError("connection lost"))
    if missing_id:
        transport.add({})
    else:
        def send(request):
            raise failure
        monkeypatch.setattr(transport, "send", send)
    args = ("subject", "hello", ["to@x"]) if action == "forward" else ("subject", "hello")
    with pytest.raises(TransportError) as error:
        getattr(item, action)(*args)
    assert error.value.outcome_unknown
    assert "Drafts" in str(error.value)
    assert "before retrying" in str(error.value)
    if not missing_id:
        assert error.value is failure


def test_draft_subject_and_html(setup):
    item, transport, _ = setup
    transport.add({"id": "draft", "body": {"contentType": "html", "content": "<p>old</p>"}})
    transport.add().add(status=202)
    item.reply("New subject", HTMLBody("<b>hello</b>"))
    assert [(r.method, r.path) for r in transport.requests] == [
        ("POST", "/users/me@example.com/messages/old-id/createReply"),
        ("PATCH", "/users/me@example.com/messages/draft"),
        ("POST", "/users/me@example.com/messages/draft/send"),
    ]
    assert transport.requests[1].json["body"] == {"contentType": "html", "content": "<b>hello</b><p>old</p>"}
    assert transport.requests[1].json["subject"] == "New subject"


@pytest.mark.parametrize("destination", ["inbox", SimpleNamespace(folder_id="inbox")])
def test_copy_and_move(setup, destination):
    item, transport, _ = setup
    transport.add({"id": "copied", "changeKey": "c"}).add({"id": "moved", "changeKey": "m"})
    assert item.copy(destination) == ("copied", "c")
    assert (item.id, item.changekey) == ("old/id", "oldkey")
    assert item.move(destination) is None
    assert (item.id, item.changekey, item.folder) == ("moved", "m", destination)
    assert [r.json for r in transport.requests] == [{"destinationId": "inbox"}] * 2


def test_well_known_folder(setup):
    item, transport, account = setup
    transport.add({"id": "new"})
    item.move(account.trash)
    assert transport.requests[0].json == {"destinationId": "deleteditems"}
    assert item.folder is account.trash


@pytest.mark.parametrize(
    "method,verb,suffix,folder",
    [
        ("delete", "POST", "/permanentDelete", None),
        ("soft_delete", "DELETE", "", "recoverableitemsdeletions"),
        ("move_to_trash", "POST", "/move", "deleteditems"),
    ],
)
def test_deletions(setup, method, verb, suffix, folder):
    item, transport, _ = setup
    transport.add(status=204)
    assert getattr(item, method)() is None
    req = transport.requests[0]
    assert (req.method, req.path) == (verb, "/users/me@example.com/messages/old-id" + suffix)
    assert (item.id, item.changekey) == (None, None)
    assert (item.folder.folder_id if item.folder else None) == folder
    if method == "move_to_trash":
        assert req.json == {"destinationId": "deleteditems"}


@pytest.mark.parametrize(
    "method,args",
    [
        ("reply", (None, "x")),
        ("reply_all", (None, "x")),
        ("forward", (None, "x", ["x@y"])),
        ("copy", ("inbox",)),
        ("move", ("inbox",)),
        ("delete", ()),
        ("soft_delete", ()),
        ("move_to_trash", ()),
    ],
)
def test_unsaved_and_missing_account(setup, method, args):
    item, transport, _ = setup
    item.account = None
    with pytest.raises(ValueError, match="must have an account"):
        getattr(item, method)(*args)
    item.account = setup[2]
    item.id = None
    with pytest.raises(ValueError, match="must have an ID"):
        getattr(item, method)(*args)
    assert not transport.requests


@pytest.mark.parametrize("status,exception", [(403, MissingPermission), (404, ErrorItemNotFound)])
def test_errors(setup, status, exception):
    item, transport, _ = setup
    transport.add(status=status)
    with pytest.raises(exception) as err:
        item.move("inbox")
    if status == 403:
        assert err.value.required == ("Mail.ReadWrite",)
    assert item.id == "old/id"


def test_send_permission_and_delete_options(setup):
    item, transport, _ = setup
    transport.add(status=403)
    with pytest.raises(MissingPermission) as err:
        item.reply(None, "hi")
    assert err.value.required == ("Mail.Send",)
    with pytest.raises(UnsupportedFeature):
        item.delete(suppress_read_receipts=False)


def test_deferred_reply_uses_original_identity_and_text_draft(setup):
    item, transport, _ = setup
    reply = item.create_reply("subject", "hello")
    item.id = "changed"
    transport.add({"id": "draft"}).add().add(status=202)
    reply.send()
    assert transport.requests[0].path.endswith("/old-id/createReply")
    assert transport.requests[0].json == {"comment": "hello"}
    assert transport.requests[1].json["subject"] == "subject"


def test_reply_requires_author_or_recipient(setup):
    item, transport, _ = setup
    item.author = None
    with pytest.raises(ValueError, match="to_recipients"):
        item.reply(None, "hello")
    assert not transport.requests
