from types import SimpleNamespace

import httpx
import pytest

from ewsgraph import errors
from ewsgraph.account import Account
from ewsgraph.attachments import FileAttachment
from ewsgraph.configuration import Configuration
from ewsgraph.items import Message
from ewsgraph.transport import FaultTolerance, HttpTransport


class Provider:
    client_id = "c"
    tenant_id = "t"

    def get_token(self, force_refresh=False, rejected_token=None):
        return "token"


def make_account(*responses):
    seen = []
    queue = list(responses)

    def handler(request):
        seen.append(request)
        response = queue.pop(0)
        if isinstance(response, Exception):
            raise response
        return response

    transport = HttpTransport(
        Provider(),
        retry_policy=FaultTolerance(max_wait=60),
        http_client=httpx.Client(transport=httpx.MockTransport(handler)),
        sleep=lambda _: None,
    )
    return Account("a@b.com", config=Configuration(transport=transport)), seen


def test_save_retries_pending_attachment_and_leaves_unconfirmed_alone():
    account, seen = make_account(
        httpx.Response(503), httpx.Response(400), httpx.Response(200, json={}),
        httpx.Response(201, json={"id": "attachment"}),
    )
    msg = Message.from_graph({"id": "draft", "subject": "old"}, account=account)
    uncertain = FileAttachment(name="uncertain", content=b"x")
    pending = FileAttachment(name="pending", content=b"y")
    with pytest.raises(errors.TransportError):
        msg.attach(uncertain)
    with pytest.raises(errors.TransportError):
        msg.attach(pending)
    msg.subject = "new"
    assert msg.save() is msg
    assert pending.attachment_id == "attachment"
    assert uncertain.attachment_id is None
    assert [request.method for request in seen] == ["POST", "POST", "PATCH", "POST"]
    assert seen[-1].read().find(b"pending") >= 0
    with pytest.raises(errors.UnconfirmedAttachmentError):
        msg._attachments_to_send()


def test_send_and_save_clears_saved_draft_identity():
    account, seen = make_account(httpx.Response(200, json={"changeKey": "new"}), httpx.Response(202))
    msg = Message.from_graph({"id": "draft", "changeKey": "old", "subject": "old"}, account=account)
    msg.subject = "new"
    msg.send_and_save()
    assert [r.method for r in seen] == ["PATCH", "POST"]
    assert msg.id is None and msg.changekey is None
    assert msg.folder is account.sent


@pytest.mark.parametrize(
    "response,exception_type",
    [
        (httpx.ReadTimeout("timeout"), errors.TransportError),
        (httpx.Response(503), errors.GraphHTTPError),
        (httpx.Response(201, json={}), errors.TransportError),
    ],
)
def test_uncertain_draft_creation_warns_with_folder(response, exception_type):
    account, seen = make_account(response)
    msg = Message(account=account, folder=SimpleNamespace(folder_id="custom-folder"))
    with pytest.raises(exception_type) as info:
        msg.save()
    assert info.value.outcome_unknown is True
    assert "draft may already exist" in str(info.value)
    assert "custom-folder" in str(info.value)
    assert "before retrying" in str(info.value)
    assert len(seen) == 1 and msg.id is None


def test_sendmail_503_is_not_retried():
    account, seen = make_account(httpx.Response(503))
    with pytest.raises(errors.GraphHTTPError) as info:
        Message(account=account, subject="hi").send()
    assert info.value.outcome_unknown is True
    assert [r.url.path for r in seen] == ["/v1.0/users/a@b.com/sendMail"]
