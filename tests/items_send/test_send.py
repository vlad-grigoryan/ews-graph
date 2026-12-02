from types import SimpleNamespace

import pytest

from ewsgraph.account import Account
from ewsgraph.configuration import Configuration
from ewsgraph.errors import (
    ErrorAccessDenied,
    MissingPermission,
    UnconfirmedAttachmentError,
    UnsupportedFeature,
)
from ewsgraph.fields import Body, HTMLBody, Mailbox
from ewsgraph.items import Message
from ewsgraph.testing import MockTransport


@pytest.fixture
def setup():
    transport = MockTransport()
    account = Account("a@example.com", config=Configuration(transport=transport))
    return account, transport


@pytest.fixture(autouse=True)
def attachment_contract(monkeypatch):
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: [], raising=False)
    monkeypatch.setattr(Message, "_upload_pending_attachments", lambda self: None, raising=False)
    monkeypatch.setattr(Message, "_mark_attachments_sent_inline", lambda self, atts: None, raising=False)


@pytest.mark.parametrize("body,kind", [(Body("text"), "text"), (HTMLBody("<b>x</b>"), "html")])
def test_send_payload(setup, body, kind):
    account, transport = setup
    transport.add(status=202)
    msg = Message(
        account=account,
        subject="Hi",
        body=body,
        to_recipients=["b@example.com", Mailbox(name="C", email_address="c@example.com")],
    )
    assert msg.send(save_copy=False) is None
    req = transport.requests[0]
    assert (req.method, req.path, req.mailbox) == ("POST", "/users/a@example.com/sendMail", "a@example.com")
    assert req.json == {
        "message": {
            "subject": "Hi",
            "body": {"contentType": kind, "content": str(body)},
            "toRecipients": [
                {"emailAddress": {"address": "b@example.com"}},
                {"emailAddress": {"name": "C", "address": "c@example.com"}},
            ],
        },
        "saveToSentItems": False,
    }


def test_send_and_save(setup):
    account, transport = setup
    transport.add(status=202)
    assert Message(account=account, subject="x").send_and_save() is True
    assert transport.requests[0].json == {"message": {"subject": "x"}, "saveToSentItems": True}


def test_draft_and_send(setup):
    account, transport = setup
    transport.add({"id": "a/b", "changeKey": "ck"}).add(status=202)
    msg = Message(account=account, folder=SimpleNamespace(folder_id="folder/1"), subject="x")
    assert msg.save() is msg
    assert (msg.id, msg.changekey) == ("a/b", "ck")
    assert transport.requests[0].path == "/users/a@example.com/mailFolders/folder-1/messages"
    assert transport.requests[0].json == {"subject": "x"}
    assert msg.send() is None
    assert transport.requests[1].path == "/users/a@example.com/messages/a-b/send"
    assert msg.id is None and msg.changekey is None


def test_tracking_and_explicit_fields(setup):
    account, transport = setup
    msg = Message.from_graph(
        {"id": "1", "changeKey": "old", "subject": "x", "isRead": False, "categories": ["a"]}, account=account
    )
    msg.is_read = True
    transport.add({"changeKey": "new"}).add({})
    assert msg.save() is msg
    assert transport.requests[0].json == {"isRead": True}
    assert msg.changekey == "new"
    msg.categories.append("b")
    msg.save(update_fields=["subject"])
    assert transport.requests[1].json == {"subject": "x"}
    transport.add({})
    msg.save()
    assert transport.requests[2].json == {"categories": ["a", "b"]}
    with pytest.raises(ValueError, match="read-only"):
        msg.save(update_fields=["is_draft"])


@pytest.mark.parametrize(
    "operation,permission", [("send", "Mail.Send"), ("save", "Mail.ReadWrite"), ("patch", "Mail.ReadWrite")]
)
def test_permission(setup, operation, permission):
    account, transport = setup
    transport.add({"error": {"code": "Denied", "innerError": {"request-id": "r"}}}, status=403)
    msg = Message(account=account, subject="x", id="1" if operation == "patch" else None)
    with pytest.raises(MissingPermission) as error:
        msg.send() if operation == "send" else msg.save()
    assert (error.value.required, error.value.status, error.value.code, error.value.request_id) == (
        (permission,),
        403,
        "Denied",
        "r",
    )


@pytest.mark.parametrize("operation,permission", [("send", "Mail.Send"), ("save", "Mail.ReadWrite")])
def test_permission_preserves_unknown_outcome_and_redacts_url(setup, monkeypatch, operation, permission):
    account, transport = setup
    original = ErrorAccessDenied("Denied https://example.com/path?token=secret", status=403)
    original.outcome_unknown = True

    def fail(request):
        raise original

    monkeypatch.setattr(transport, "send", fail)
    msg = Message(account=account, subject="x")
    with pytest.raises(MissingPermission) as error:
        getattr(msg, operation)()
    assert error.value.outcome_unknown is True
    assert "https://example.com/path?<redacted>" in str(error.value)
    assert "secret" not in str(error.value)
    assert error.value.required == (permission,)
    assert error.value.__cause__ is original


def test_rejections(setup):
    account, transport = setup
    with pytest.raises(ValueError, match="account"):
        Message().send()
    with pytest.raises(ValueError, match="only valid"):
        Message(account=account).save(update_fields=["subject"])
    with pytest.raises(UnsupportedFeature):
        Message(account=account).send(copy_to_folder=SimpleNamespace(folder_id="other"))
    with pytest.raises(UnsupportedFeature):
        Message(account=account, id="1").send(save_copy=False)
    assert not transport.requests


def test_attachment_branches(setup, monkeypatch):
    import ewsgraph.attachments as attachments

    account, transport = setup
    monkeypatch.setattr(attachments, "needs_upload", lambda atts: atts == ["large"], raising=False)
    monkeypatch.setattr(attachments, "inline_payload", lambda atts: [{"name": atts[0]}], raising=False)
    uploaded = []
    monkeypatch.setattr(Message, "_upload_pending_attachments", lambda self: uploaded.append(self.id))
    marked = []
    monkeypatch.setattr(Message, "_mark_attachments_sent_inline", lambda self, atts: marked.append(atts))
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: [self.subject])
    transport.add(status=202).add({"id": "draft"}).add(status=202)
    Message(account=account, subject="small").send()
    Message(account=account, subject="large").send()
    assert transport.requests[0].json["message"]["attachments"] == [{"name": "small"}]
    assert transport.requests[1].path.endswith("/mailFolders/drafts/messages")
    assert transport.requests[2].path.endswith("/messages/draft/send")
    assert uploaded == ["draft"]
    assert marked == [["small"]]


def test_existing_send_and_save_updates_first(setup):
    account, transport = setup
    msg = Message.from_graph({"id": "1", "subject": "old"}, account=account)
    msg.subject = "new"
    transport.add({"changeKey": "2"}).add(status=202)
    assert msg.send_and_save() is None
    assert [(r.method, r.path, r.json) for r in transport.requests] == [
        ("PATCH", "/users/a@example.com/messages/1", {"subject": "new"}),
        ("POST", "/users/a@example.com/messages/1/send", None),
    ]


def test_unchanged_save_does_not_patch(setup):
    account, transport = setup
    msg = Message.from_graph({"id": "1", "isRead": False}, account=account)
    assert msg.save() is msg
    assert not transport.requests


def test_inline_draft_attachment(setup, monkeypatch):
    import ewsgraph.attachments as attachments

    account, transport = setup
    monkeypatch.setattr(attachments, "needs_upload", lambda atts: False, raising=False)
    monkeypatch.setattr(attachments, "inline_payload", lambda atts: [{"name": "file"}], raising=False)
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: ["file"])
    marked = []
    monkeypatch.setattr(Message, "_mark_attachments_sent_inline", lambda self, atts: marked.append(atts))
    transport.add({"id": "1"})
    Message(account=account).save()
    assert transport.requests[0].json == {"attachments": [{"name": "file"}]}
    assert marked == [["file"]]


@pytest.mark.parametrize("old,new,kind", [(Body, HTMLBody, "html"), (HTMLBody, Body, "text")])
def test_body_type_change_is_patched(setup, old, new, kind):
    account, transport = setup
    msg = Message(account=account, body=old("x"))
    transport.add({"id": "1"}).add({})
    msg.save()
    msg.body = new("x")
    msg.save()
    assert transport.requests[1].json == {"body": {"contentType": kind, "content": "x"}}


def test_failed_upload_keeps_draft_and_retry_cannot_send_unconfirmed(setup, monkeypatch):
    import ewsgraph.attachments as attachments

    account, transport = setup
    state = {"unconfirmed": False}
    monkeypatch.setattr(attachments, "needs_upload", lambda atts: True)

    def pending(self):
        if state["unconfirmed"]:
            raise UnconfirmedAttachmentError(("file",), self.id)
        return ["file"]

    def upload(self):
        state["unconfirmed"] = True
        raise TimeoutError("upload outcome unknown")

    monkeypatch.setattr(Message, "_attachments_to_send", pending)
    monkeypatch.setattr(Message, "_upload_pending_attachments", upload)
    transport.add({"id": "draft"})
    msg = Message(account=account)
    with pytest.raises(TimeoutError):
        msg.send()
    assert msg.id == "draft"
    with pytest.raises(UnconfirmedAttachmentError):
        msg.send()
    assert [r.path for r in transport.requests] == ["/users/a@example.com/mailFolders/drafts/messages"]


@pytest.mark.parametrize("operation", ["send", "send_and_save"])
def test_saved_draft_checks_and_uploads_before_send(setup, monkeypatch, operation):
    account, transport = setup
    events = []
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: events.append("check") or ["file"])
    monkeypatch.setattr(Message, "_upload_pending_attachments", lambda self: events.append("upload"))
    msg = Message.from_graph({"id": "1", "subject": "old"}, account=account)
    if operation == "send_and_save":
        msg.subject = "new"
        transport.add({})
    transport.add(status=202)
    getattr(msg, operation)()
    assert events == ["check", "upload"]
    assert [r.method for r in transport.requests] == (
        ["PATCH", "POST"] if operation == "send_and_save" else ["POST"]
    )


def test_save_large_attachment_keeps_draft_on_upload_failure(setup, monkeypatch):
    import ewsgraph.attachments as attachments

    account, transport = setup
    monkeypatch.setattr(attachments, "needs_upload", lambda atts: True)
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: ["file"])

    def fail(self):
        assert self.id == "draft"
        raise TimeoutError("upload failed")

    monkeypatch.setattr(Message, "_upload_pending_attachments", fail)
    transport.add({"id": "draft"})
    msg = Message(account=account)
    with pytest.raises(TimeoutError):
        msg.save()
    assert msg.id == "draft"
    assert "attachments" not in transport.requests[0].json


def test_definite_upload_failure_is_retried_before_send(setup, monkeypatch):
    import ewsgraph.attachments as attachments

    account, transport = setup
    attempts = []
    monkeypatch.setattr(attachments, "needs_upload", lambda atts: True)
    monkeypatch.setattr(Message, "_attachments_to_send", lambda self: ["file"])

    def upload(self):
        attempts.append((self.id, len(transport.requests)))
        if len(attempts) == 1:
            raise ValueError("definite failure")

    monkeypatch.setattr(Message, "_upload_pending_attachments", upload)
    transport.add({"id": "draft"}).add(status=202)
    msg = Message(account=account)
    with pytest.raises(ValueError, match="definite failure"):
        msg.send()
    msg.send()
    assert attempts == [("draft", 1), ("draft", 1)]
    assert transport.requests[1].path.endswith("/messages/draft/send")
