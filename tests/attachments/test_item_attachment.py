"""ItemAttachment (v0.2): reading the attached item, creating one, and Message.mime_content. Offline.

The Graph answers are shaped like the ones the tenant gave on 12.11.2026 (probe in the PR notes):
the attached item comes with $expand=microsoft.graph.itemattachment/item, id "", its own
attachments inline with their contentBytes.
"""

import base64

import pytest
from att_support import BASE, file_json, saved, unsaved

from ewsgraph.attachments import INLINE_LIMIT, FileAttachment, ItemAttachment, inline_payload, needs_upload
from ewsgraph.attachments._models import ATTACHED, PENDING, UNCONFIRMED
from ewsgraph.attachments._upload import ITEM_JSON_LIMIT
from ewsgraph.errors import EwsGraphError, MissingPermission, UnsupportedFeature, UnsupportedField
from ewsgraph.fields import UTC, EWSDateTime, HTMLBody, Mailbox
from ewsgraph.items import CalendarItem, MeetingRequest, Message
from ewsgraph.testing.fixtures import MAILBOX, make_account

EXPAND = {"$expand": "microsoft.graph.itemattachment/item"}
MSG_PATH = f"/users/{MAILBOX}/messages"
DEEP = base64.b64encode(b"deep bytes").decode()

ATTACHED_MESSAGE = {
    "@odata.type": "#microsoft.graph.message",
    "id": "",
    "createdDateTime": "2026-11-12T19:31:18Z",
    "lastModifiedDateTime": "2026-11-12T19:31:19Z",
    "hasAttachments": True,
    "subject": "inner via mime",
    "internetMessageId": "<inner@example.com>",
    "isRead": True,
    "isDraft": False,
    "conversationId": "CONV",
    "sentDateTime": "2026-11-03T10:00:00Z",
    "body": {"contentType": "html", "content": "<html><body><p>inner</p></body></html>"},
    "from": {"emailAddress": {"name": "Some One", "address": "someone@example.com"}},
    "sender": {"emailAddress": {"name": "Some One", "address": "someone@example.com"}},
    "toRecipients": [{"emailAddress": {"name": "Me", "address": MAILBOX}}],
    "ccRecipients": [{"emailAddress": {"name": "cc@example.com", "address": "cc@example.com"}}],
    "attachments": [
        {"@odata.type": "#microsoft.graph.fileAttachment", "id": "N1", "name": "pic.png",
         "contentType": "image/png", "size": 165, "isInline": False,
         "lastModifiedDateTime": "2026-11-12T19:39:00Z",
         "contentId": "pic1@x", "contentLocation": None, "contentBytes": DEEP},
        {"@odata.type": "#microsoft.graph.itemAttachment", "id": "N2", "name": "level2",
         "contentType": "message/rfc822", "size": 2830, "isInline": False,
         "lastModifiedDateTime": "2026-11-12T19:39:00Z"},
    ],
}
ATTACHED_EVENT = {
    "@odata.type": "#microsoft.graph.event", "id": "", "subject": "g event", "isAllDay": False,
    "isCancelled": False, "type": "singleInstance", "body": {"contentType": "text", "content": ""},
    "start": {"dateTime": "2026-12-01T10:00:00.0000000Z", "timeZone": "UTC"},
    "end": {"dateTime": "2026-12-01T11:00:00.0000000Z", "timeZone": "UTC"},
    "organizer": {"emailAddress": {"name": "Me", "address": MAILBOX}},
}


def _entry(attachment_id="IT1", name="inner.eml", **extra):
    return {"@odata.type": "#microsoft.graph.itemAttachment", "id": attachment_id, "name": name,
            "contentType": "message/rfc822", "size": 4518, "isInline": False,
            "lastModifiedDateTime": "2026-11-12T19:31:19Z", **extra}


def _listed(transport, *entries):
    msg = saved(transport)
    transport.add({"value": list(entries or [_entry()])})
    return msg, msg.attachments


def _created(attachment_id="IT9", name="fwd", size=2173):
    return {"@odata.type": "#microsoft.graph.itemAttachment", "id": attachment_id, "name": name,
            "contentType": None, "size": size, "isInline": False,
            "lastModifiedDateTime": "2026-11-12T19:31:19Z"}


def _inner(**fields):
    fields.setdefault("subject", "inner")
    return Message(**fields)


def _item_json(item, graph_type="#microsoft.graph.message"):
    return {**item.to_graph(), "@odata.type": graph_type}


# --- reading the attached item -------------------------------------------------------------------


def test_item_is_read_once_with_expand(transport):
    msg, (att,) = _listed(transport)
    transport.add(_entry(item=ATTACHED_MESSAGE))
    item = att.item
    request = transport.requests[1]
    assert (request.method, request.path, dict(request.params)) == ("GET", f"{BASE}/IT1", EXPAND)
    assert type(item) is Message
    assert (item.id, item.changekey, item.folder, item.account) == (None, None, None, msg.account)
    assert item.subject == "inner via mime"
    assert isinstance(item.body, HTMLBody) and "<p>inner</p>" in item.body
    assert item.author == Mailbox(name="Some One", email_address="someone@example.com")
    assert [r.email_address for r in item.to_recipients] == [MAILBOX]
    assert [r.email_address for r in item.cc_recipients] == ["cc@example.com"]
    assert item.datetime_sent == EWSDateTime(2026, 11, 3, 10, tzinfo=UTC)
    assert item.datetime_received is None  # Graph has none for an attached message
    assert (item.is_draft, item.message_id, item.has_attachments) == (False, "<inner@example.com>", True)
    assert att.item is item
    assert len(transport.requests) == 2


def test_attached_items_own_attachments_come_with_it(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item=ATTACHED_MESSAGE))
    nested_item, nested_file = att.item.attachments  # Graph lists the file first; exchangelib's order
    assert isinstance(nested_file, FileAttachment)
    assert (nested_file.name, nested_file.content) == ("pic.png", b"deep bytes")
    assert nested_file.content_id == "pic1@x"
    assert nested_file.parent_item is att.item
    assert type(nested_item) is ItemAttachment and nested_item.name == "level2"
    with pytest.raises(UnsupportedFeature, match="attached to an attached item") as info:
        nested_item.item  # noqa: B018
    assert "mime_content" in info.value.replacement
    assert len(transport.requests) == 2  # all of it came in the one expanded answer


def test_attached_event_is_a_calendar_item(transport):
    _, (att,) = _listed(transport, _entry(name="g-event", contentType=None))
    transport.add(_entry(name="g-event", item=ATTACHED_EVENT))
    item = att.item
    assert type(item) is CalendarItem
    assert (item.id, item.subject, item.folder) == (None, "g event", None)
    assert item.start == EWSDateTime(2026, 12, 1, 10, tzinfo=UTC)
    assert item.end == EWSDateTime(2026, 12, 1, 11, tzinfo=UTC)
    with pytest.raises(UnsupportedField) as info:
        item.mime_content  # noqa: B018
    assert "405" in info.value.reason


def test_attached_meeting_request_keeps_its_class(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item={**ATTACHED_MESSAGE, "@odata.type": "#microsoft.graph.eventMessageRequest",
                               "meetingMessageType": "meetingRequest", "attachments": []}))
    assert type(att.item) is MeetingRequest
    assert att.item.id is None


def test_attachments_graph_left_out_are_not_an_empty_list(transport):
    # tenant 14.11.2026: an NDR's attached meeting request (with a file) came with hasAttachments true
    # and no attachments array; EWS lists the file
    request = {key: value for key, value in ATTACHED_MESSAGE.items() if key != "attachments"}
    request.update({"@odata.type": "#microsoft.graph.eventMessageRequest", "hasAttachments": True})
    _, (att,) = _listed(transport)
    transport.add(_entry(item=request))
    item = att.item
    assert type(item) is MeetingRequest
    with pytest.raises(UnsupportedFeature, match="did not send the attachments") as info:
        item.attachments  # noqa: B018
    assert "mime_content" in info.value.replacement
    assert len(transport.requests) == 2  # no listing attempt: the attached item has no id


def test_an_attached_item_without_attachments_has_an_empty_list(transport):
    plain = {key: value for key, value in ATTACHED_MESSAGE.items() if key != "attachments"}
    plain["hasAttachments"] = False
    _, (att,) = _listed(transport)
    transport.add(_entry(item=plain))
    assert att.item.attachments == []


def test_an_attached_contact_is_a_contact(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item={"@odata.type": "#microsoft.graph.contact", "id": "", "givenName": "Probe",
                               "displayName": "Probe Contact", "emailAddresses": [{"address": "p@x.com"}]}))
    item = att.item
    assert type(item).__name__ == "Contact" and item.id is None
    assert (item.given_name, item.display_name) == ("Probe", "Probe Contact")
    assert [e.email for e in item.email_addresses] == ["p@x.com"]


def test_other_attached_item_types_are_refused(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item={"@odata.type": "#microsoft.graph.post", "id": ""}))
    with pytest.raises(UnsupportedFeature, match="microsoft.graph.post"):
        att.item  # noqa: B018


def test_entity_without_item_raises(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry())
    with pytest.raises(EwsGraphError, match="no item"):
        att.item  # noqa: B018


def test_reading_needs_a_saved_parent_with_an_account(transport):
    with pytest.raises(ValueError, match="must have an account"):
        ItemAttachment(name="x", attachment_id="IT1").item  # noqa: B018
    with pytest.raises(ValueError, match="has no id"):
        ItemAttachment(name="x", attachment_id="IT1", parent_item=unsaved(transport)).item  # noqa: B018
    assert transport.requests == []


def test_reading_403_is_missing_mail_read(transport):
    _, (att,) = _listed(transport)
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        att.item  # noqa: B018
    assert info.value.required == ("Mail.Read",)


def test_expanded_entity_needs_no_request(transport):
    msg = Message.from_graph({"id": "MSG1", "attachments": [_entry(item=ATTACHED_MESSAGE)]},
                             account=make_account(transport))
    assert msg.attachments[0].item.subject == "inner via mime"
    assert transport.requests == []


def test_local_item_and_setter(transport):
    inner = _inner()
    att = ItemAttachment(name="fwd", item=inner)
    assert att.item is inner
    other = _inner(subject="other")
    att.item = other
    assert att.item is other
    with pytest.raises(TypeError, match="must be of type Item"):
        att.item = object()
    with pytest.raises(TypeError):
        att.item = None
    assert ItemAttachment(name="empty").item is None
    assert transport.requests == []


# --- mime_content --------------------------------------------------------------------------------


def test_attached_message_mime_is_the_attachment_value(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item=ATTACHED_MESSAGE))
    transport.add_content(b"From: <someone@example.com>\r\nSubject: inner\r\n\r\nbody",
                          headers={"Content-Type": "text/plain"})
    item = att.item
    assert item.mime_content.startswith(b"From: <someone@example.com>")
    assert item.mime_content.endswith(b"body")  # kept: one request
    request = transport.requests[2]
    assert (request.method, request.path) == ("GET", f"{BASE}/IT1/$value")
    assert len(transport.requests) == 3


def test_message_mime_is_one_get_kept_until_the_item_changes(transport):
    msg = Message(account=make_account(transport), id="MSG1", changekey="CK1")
    transport.add_content(b"MIME 1").add_content(b"MIME 2")
    assert msg.mime_content == b"MIME 1"
    assert msg.mime_content == b"MIME 1"
    assert [(r.method, r.path) for r in transport.requests] == [("GET", f"{MSG_PATH}/MSG1/$value")]
    msg.changekey = "CK2"  # a save changes it
    assert msg.mime_content == b"MIME 2"
    assert len(transport.requests) == 2


def test_unsaved_message_has_no_mime(transport):
    assert unsaved(transport).mime_content is None
    assert transport.requests == []


def test_mime_answered_as_json_raises(transport):
    msg = saved(transport)
    transport.add({"unexpected": True})
    with pytest.raises(EwsGraphError, match="not MIME"):
        msg.mime_content  # noqa: B018


def test_mime_403_is_missing_mail_read(transport):
    msg = saved(transport)
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        msg.mime_content  # noqa: B018
    assert info.value.required == ("Mail.Read",)


def test_mime_cannot_be_set_or_selected():
    msg = Message()
    with pytest.raises(UnsupportedFeature, match="from MIME"):
        msg.mime_content = b"From: a\r\n\r\nx"
    with pytest.raises(UnsupportedField) as info:
        Message(mime_content=b"x")
    assert "one GET" in info.value.replacement
    with pytest.raises(UnsupportedField) as info:
        CalendarItem().mime_content  # noqa: B018
    assert "405" in info.value.reason


def test_saved_message_without_account_cannot_read_mime():
    with pytest.raises(ValueError, match="must have an account"):
        Message(id="MSG1").mime_content  # noqa: B018


# --- creating ------------------------------------------------------------------------------------


def test_attach_to_a_saved_item_posts_the_item_json(transport):
    msg = saved(transport)
    inner = _inner(body=HTMLBody("<p>x</p>"), to_recipients=[Mailbox(email_address="b@example.com")])
    att = ItemAttachment(name="fwd", item=inner)
    transport.add(_created(), status=201)
    msg.attach(att)
    (request,) = transport.requests
    assert (request.method, request.path) == ("POST", BASE)
    assert request.json == {
        "@odata.type": "#microsoft.graph.itemAttachment",
        "name": "fwd",
        "isInline": False,
        "item": {
            "@odata.type": "#microsoft.graph.message",
            "subject": "inner",
            "body": {"contentType": "html", "content": "<p>x</p>"},
            "toRecipients": [{"emailAddress": {"address": "b@example.com"}}],
        },
    }
    assert (att.attachment_id, att._state, att.size, att.parent_item) == ("IT9", ATTACHED, 2173, msg)
    assert att.item is inner  # the local item stays; nothing is read back
    assert msg._attachment_state().items == [att]


def test_attached_event_and_attachment_fields(transport):
    msg = saved(transport)
    event = CalendarItem(subject="ev", start=EWSDateTime(2026, 12, 1, 10, tzinfo=UTC),
                         end=EWSDateTime(2026, 12, 1, 11, tzinfo=UTC))
    att = ItemAttachment(name="meeting", item=event, content_type="text/calendar", is_inline=True)
    transport.add(_created(name="meeting"), status=201)
    msg.attach(att)
    body = transport.requests[0].json
    assert body["item"] == _item_json(event, "#microsoft.graph.event")
    assert body["item"]["start"] == {"dateTime": "2026-12-01T10:00:00", "timeZone": "UTC"}
    assert (body["contentType"], body["isInline"]) == ("text/calendar", True)


def test_send_carries_the_item_inline(transport):
    inner = _inner()
    att = ItemAttachment(name="fwd", item=inner)
    msg = Message(account=make_account(transport), subject="outer", attachments=[att])
    transport.add(status=202)
    msg.send(save_copy=False)
    (request,) = transport.requests
    assert request.path == f"/users/{MAILBOX}/sendMail"
    assert request.json["message"]["attachments"] == [
        {"@odata.type": "#microsoft.graph.itemAttachment", "name": "fwd", "isInline": False,
         "item": _item_json(inner)}
    ]
    assert att._state == ATTACHED and att.parent_item is msg


def test_save_carries_the_item_inline(transport):
    inner = _inner()
    msg = Message(account=make_account(transport), subject="outer",
                  attachments=[ItemAttachment(name="fwd", item=inner)])
    transport.add({"id": "MSG1", "changeKey": "CK"}, status=201)
    msg.save()
    (request,) = transport.requests
    assert request.path == f"/users/{MAILBOX}/mailFolders/drafts/messages"
    assert request.json["attachments"][0]["item"] == _item_json(inner)


def test_large_item_goes_by_post_after_the_draft(transport):
    big = _inner(body="x" * 3_500_000)  # JSON under 4 MB; 3/4 of it is over INLINE_LIMIT
    att = ItemAttachment(name="big", item=big)
    msg = Message(account=make_account(transport), subject="outer", attachments=[att])
    transport.add({"id": "MSG1", "changeKey": "CK"}, status=201)
    transport.add(_created(name="big", size=3_600_000), status=201)
    transport.add(status=202)
    msg.send()
    assert [(r.method, r.path) for r in transport.requests] == [
        ("POST", f"/users/{MAILBOX}/mailFolders/drafts/messages"),
        ("POST", BASE),
        ("POST", f"{MSG_PATH}/MSG1/send"),
    ]
    assert "attachments" not in transport.requests[0].json
    assert transport.requests[1].json["item"]["body"]["content"] == "x" * 3_500_000
    assert att.attachment_id == "IT9"


def test_item_json_counts_three_quarters_against_the_inline_limit():
    assert not needs_upload([ItemAttachment(name="a", item=_inner(body="x" * INLINE_LIMIT))])
    assert needs_upload([ItemAttachment(name="a", item=_inner(body="x" * 3_400_000))])
    mixed = [FileAttachment("f.bin", bytes(2_000_000)),
             ItemAttachment(name="a", item=_inner(body="x" * 1_000_000))]
    assert needs_upload(mixed)
    with pytest.raises(ValueError, match="INLINE_LIMIT"):
        inline_payload(mixed)


def test_item_over_four_megabytes_is_refused_before_any_request(transport):
    msg = saved(transport)
    att = ItemAttachment(name="huge", item=_inner(body="x" * ITEM_JSON_LIMIT))
    with pytest.raises(ValueError, match="4 MB"):
        msg.attach(att)
    assert transport.requests == []
    assert msg._attachment_state().items == []


def test_item_with_its_own_attachments_is_refused(transport):
    msg = saved(transport)
    inner = _inner(attachments=[FileAttachment("a.txt", b"x")])
    att = ItemAttachment(name="fwd", item=inner)
    with pytest.raises(UnsupportedFeature, match="drops the attachments") as info:
        msg.attach(att)
    assert "mime_content" in info.value.replacement
    assert transport.requests == []
    assert att.parent_item is None and msg._attachment_state().items == []


def test_saved_item_is_listed_before_it_is_attached(transport):
    account = make_account(transport)
    with_files = Message(account=account, id="IN1")
    transport.add({"value": [file_json("F1", "a.pdf")]})
    with pytest.raises(UnsupportedFeature, match="has 1"):
        inline_payload([ItemAttachment(name="fwd", item=with_files)])
    without = Message(account=account, id="IN2", subject="plain")
    transport.add({"value": []})
    assert inline_payload([ItemAttachment(name="fwd", item=without)])[0]["item"] == _item_json(without)
    paths = [r.path for r in transport.requests]
    assert paths == [f"{MSG_PATH}/IN1/attachments", f"{MSG_PATH}/IN2/attachments"]


def test_saved_event_with_attachments_is_refused(transport):
    event = CalendarItem.from_graph({"id": "EV1", "subject": "ev", "hasAttachments": True},
                                    account=make_account(transport))
    transport.add({"value": [file_json("F1", "agenda.pdf")]})
    with pytest.raises(UnsupportedFeature, match="CalendarItem has 1") as info:
        inline_payload([ItemAttachment(name="ev", item=event)])
    assert info.value.replacement is None  # an event has no MIME to attach instead
    assert [r.path for r in transport.requests] == [f"/users/{MAILBOX}/events/EV1/attachments"]


def test_items_graph_cannot_attach(transport):
    msg = unsaved(transport)
    with pytest.raises(UnsupportedFeature, match="MeetingRequest"):
        msg.attach(ItemAttachment(name="m", item=MeetingRequest()))
    with pytest.raises(UnsupportedFeature, match="content_id"):
        msg.attach(ItemAttachment(name="m", item=_inner(), content_id="cid1"))
    with pytest.raises(ValueError, match="needs a name"):
        inline_payload([ItemAttachment(item=_inner())])
    assert msg.attachments == [] and transport.requests == []


def test_a_read_item_attachment_is_copied_to_a_new_message(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item={**ATTACHED_MESSAGE, "hasAttachments": False, "attachments": []}))
    new = Message(account=make_account(transport), subject="fwd as attachment")
    new.attach(att)  # the copy reads the item
    (copy,) = new.attachments
    assert copy is not att and copy.item is att.item and copy.parent_item is new
    assert (att.parent_item.id, att.attachment_id) == ("MSG1", "IT1")
    transport.add(status=202)
    new.send(save_copy=False)
    sent = transport.requests[-1].json["message"]["attachments"][0]
    assert sent["name"] == "inner.eml" and sent["contentType"] == "message/rfc822"
    assert sent["item"]["subject"] == "inner via mime"
    assert sent["item"]["from"] == {"emailAddress": {"address": "someone@example.com", "name": "Some One"}}
    assert "sentDateTime" not in sent["item"]  # read-only, as in exchangelib


def test_a_read_item_with_its_own_attachments_cannot_be_copied(transport):
    _, (att,) = _listed(transport)
    transport.add(_entry(item=ATTACHED_MESSAGE))
    new = Message(account=make_account(transport), subject="fwd")
    new.attach(att)
    with pytest.raises(UnsupportedFeature, match="has 2"):
        new.send()
    assert len(transport.requests) == 2  # the listing and the item; nothing was sent


def test_failed_post_records_the_state(transport):
    msg = saved(transport)
    refused = ItemAttachment(name="a", item=_inner())
    transport.add({"error": {"code": "ErrorInvalidRequest", "message": "bad"}}, status=400)
    with pytest.raises(Exception, match="bad"):
        msg.attach(refused)
    assert refused._state == PENDING
    unknown = ItemAttachment(name="b", item=_inner())
    transport.add({"error": {"code": "UnknownError", "message": "gateway"}}, status=504)
    with pytest.raises(Exception, match="504"):
        msg.attach(unknown)
    assert unknown._state == UNCONFIRMED


def test_a_new_message_sends_its_item_attachment_again(transport):
    msg = unsaved(transport)
    att = ItemAttachment(name="fwd", item=_inner())
    msg.attach(att)
    att.attachment_id, att._state = "OLD", ATTACHED  # from an earlier draft of this object
    assert msg._attachments_to_send() == [att]
    assert att.attachment_id is None
