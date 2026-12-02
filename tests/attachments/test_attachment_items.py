"""AttachmentsMixin on Message: attachments=, attach, detach, the attachments property, send-side state."""

import base64

import pytest
from att_support import BASE, data, file_json, saved, unsaved

from ewsgraph.attachments import Attachment, AttachmentId, FileAttachment, ItemAttachment
from ewsgraph.attachments._models import ATTACHED, PENDING
from ewsgraph.errors import EwsGraphError, MissingPermission, UnsupportedFeature, UnsupportedField
from ewsgraph.items import Message
from ewsgraph.testing.fixtures import MAILBOX, make_account

LIST_PARAMS = {"$select": "id,name,contentType,size,isInline,lastModifiedDateTime"}


def _listing(*entries, next_link=None):
    body = {"value": list(entries)}
    if next_link:
        body["@odata.nextLink"] = next_link
    return body


# --- unsaved items: everything stays local ------------------------------------------------------


def test_constructor_kwarg_queues_without_requests(transport):
    att = FileAttachment("a.txt", b"x")
    msg = Message(account=make_account(transport), subject="hi", attachments=[att])
    assert msg.attachments == [att]
    assert att.parent_item is msg
    assert msg.subject == "hi"
    assert transport.requests == []


def test_attach_forms_and_no_duplicates(transport):
    msg = unsaved(transport)
    a, b, c, d = (FileAttachment(f"{n}.txt", b"x") for n in "abcd")
    msg.attach(a)
    msg.attach(b, c)
    msg.attach([a, d])
    msg.attach(attachments=[b])
    assert msg.attachments == [a, b, c, d]
    assert transport.requests == []


def test_attach_rejects_wrong_types_before_changing_anything(transport):
    msg = unsaved(transport)
    good = FileAttachment("a.txt", b"x")
    with pytest.raises(TypeError, match="must be of type Item"):
        msg.attach(good, ItemAttachment(name="fwd", item=object()))
    with pytest.raises(ValueError, match="has no item"):
        msg.attach(good, ItemAttachment(name="fwd"))
    with pytest.raises(TypeError):
        msg.attach("a.txt")
    with pytest.raises(TypeError):
        msg.attach([good, b"bytes"])
    with pytest.raises(TypeError):
        msg.attach(42)
    assert msg.attachments == []
    assert good.parent_item is None


def test_to_send_on_unsaved_item_returns_all_every_time(transport):
    msg = unsaved(transport)
    a, b = FileAttachment("a.txt", b"x"), FileAttachment("b.txt", b"y")
    msg.attach(a, b)
    assert msg._attachments_to_send() == [a, b]
    assert msg._attachments_to_send() == [a, b]  # non-destructive
    msg._mark_attachments_sent_inline([a, b])  # sendMail answered 202
    assert a._state == b._state == ATTACHED
    # An unsaved item has nothing on the server: a second send carries them again (exchangelib).
    assert msg._attachments_to_send() == [a, b]
    assert a._state == PENDING
    assert msg.attachments == [a, b]


def test_to_send_clears_ids_left_by_an_earlier_draft(transport):
    msg = unsaved(transport)
    att = FileAttachment("a.txt", b"x")
    msg.attach(att)
    att.attachment_id, att._state = "FROM-OLD-DRAFT", ATTACHED  # draft + upload + send clears msg.id
    assert msg._attachments_to_send() == [att]
    assert att.attachment_id is None and att._state == PENDING


def test_to_send_raises_before_changing_anything(transport):
    msg = unsaved(transport)
    good = FileAttachment("a.txt", b"x")
    msg.attach(good)
    good.attachment_id, good._state = "OLD", ATTACHED
    msg.attachments.append(ItemAttachment(name="fwd", item=object()))
    with pytest.raises(TypeError):
        msg._attachments_to_send()
    assert (good.attachment_id, good._state) == ("OLD", ATTACHED)


def test_appended_to_list_is_pending(transport):
    msg = unsaved(transport)
    att = FileAttachment("a.txt", b"x")
    msg.attachments.append(att)
    assert msg._attachments_to_send() == [att]
    assert att.parent_item is msg


def test_detach_on_unsaved_item(transport):
    msg = unsaved(transport)
    a, b = FileAttachment("a.txt", b"x"), FileAttachment("b.txt", b"y")
    msg.attach(a, b)
    msg.detach(a)
    assert msg.attachments == [b]
    assert a.parent_item is None
    msg.detach([b])
    assert msg.attachments == []
    with pytest.raises(ValueError, match="does not belong"):
        msg.detach(FileAttachment("c.txt", b"z"))
    assert transport.requests == []


def test_setter_replaces_the_list(transport):
    msg = unsaved(transport)
    a, b = FileAttachment("a.txt", b"x"), FileAttachment("b.txt", b"y")
    msg.attachments = [a]
    msg.attachments = [b]
    assert msg.attachments == [b] and a.parent_item is None
    msg.attachments = None
    assert msg.attachments == []


# --- saved items: server side at once -----------------------------------------------------------


def test_attach_on_saved_item_uploads_at_once(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"hello")
    transport.add({"id": "ATT1", "size": 300}, status=201)
    msg.attach(att)
    (request,) = transport.requests
    assert (request.method, request.path, request.mailbox) == ("POST", BASE, MAILBOX)
    assert request.json["contentBytes"] == base64.b64encode(b"hello").decode()
    assert att.attachment_id == "ATT1" and att._state == ATTACHED
    assert msg._attachments_to_send() == []

    # Reading the list merges Graph's view; our object keeps its identity.
    transport.add(_listing(file_json("ATT1", "a.txt", size=310), file_json("ATT0", "old.pdf")))
    listed = msg.attachments
    assert listed[0] is att and att.size == 310
    assert listed[1].name == "old.pdf" and listed[1].parent_item is msg
    assert transport.requests[1].params == LIST_PARAMS
    assert msg.attachments is listed  # cached: no second GET
    assert len(transport.requests) == 2


def test_attach_on_saved_item_validates_all_first(transport):
    msg = saved(transport)
    with pytest.raises(ValueError, match="name"):
        msg.attach(FileAttachment("a.txt", b"x"), FileAttachment(content=b"y"))
    assert transport.requests == []


def test_constructor_kwarg_on_saved_item_uploads(transport):
    att = FileAttachment("a.txt", b"x")
    transport.add({"id": "ATT1"}, status=201)
    msg = Message(account=make_account(transport), id="MSG1", attachments=att)
    assert att.attachment_id == "ATT1" and att.parent_item is msg


def test_detach_on_saved_item_deletes(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "a.pdf"), file_json("ATT2", "b.pdf")))
    first, second = msg.attachments
    transport.add(None, status=204)
    msg.detach(first)
    delete = transport.requests[-1]
    assert (delete.method, delete.path, delete.mailbox) == ("DELETE", BASE + "/ATT1", MAILBOX)
    assert msg.attachments == [second]
    assert first.parent_item is None and first.attachment_id is None


def test_attachment_detach_method(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "a.pdf")))
    (att,) = msg.attachments
    transport.add(None, status=204)
    att.detach()
    assert msg.attachments == [] and att.attachment_id is None
    with pytest.raises(ValueError, match="has not been created"):
        att.detach()


def test_attachment_attach_method(transport):
    msg = saved(transport)
    att = FileAttachment("a.txt", b"x", parent_item=msg)
    transport.add({"id": "ATT9"}, status=201)
    att.attach()
    assert att.attachment_id == "ATT9" and msg._attachment_state().items == [att]
    with pytest.raises(ValueError, match="already been created"):
        att.attach()
    with pytest.raises(ValueError, match="must have an account"):
        FileAttachment("b.txt", b"y").attach()
    with pytest.raises(ValueError, match="saved first"):
        FileAttachment("b.txt", b"y", parent_item=unsaved(transport)).attach()


def test_inline_created_attachments_are_matched_by_name(transport):
    """send()/save() put small attachments inline in POST /messages: Graph knows their ids, we do not."""
    msg = unsaved(transport)
    a, b = FileAttachment("same.txt", b"1"), FileAttachment("same.txt", b"2")
    msg.attach(a, b)
    pending = msg._attachments_to_send()  # D2 sends them inline in POST /messages ...
    assert pending == [a, b]
    msg.id = "MSG1"  # ... stores the new id ...
    msg._mark_attachments_sent_inline(pending)  # ... and marks them
    transport.add(_listing(file_json("ID-A", "same.txt"), file_json("ID-B", "same.txt"),
                           file_json("ID-C", "other.txt")))
    listed = msg.attachments
    assert listed[:2] == [a, b] and (a.attachment_id, b.attachment_id) == ("ID/A", "ID/B")
    assert listed[2].name == "other.txt"
    assert msg._attachments_to_send() == []


def test_detach_resolves_the_id_of_an_inline_created_attachment(transport):
    msg = unsaved(transport)
    att = FileAttachment("a.txt", b"x")
    msg.attach(att)
    msg._attachments_to_send()
    msg.id = "MSG1"
    msg._mark_attachments_sent_inline([att])
    transport.add(_listing(file_json("ID-A", "a.txt"))).add(None, status=204)
    msg.detach(att)
    assert [(r.method, r.path) for r in transport.requests] == [("GET", BASE), ("DELETE", BASE + "/ID-A")]


def test_not_marked_stays_pending_after_the_draft_is_created(transport):
    msg = unsaved(transport)
    att = FileAttachment("a.txt", b"x")
    msg.attach(att)
    msg._attachments_to_send()
    msg.id = "MSG1"  # draft created without it (large), upload not done yet or failed
    assert msg._attachments_to_send() == [att]
    transport.add(_listing())
    assert msg.attachments == [att]  # still in the list after Graph's (empty) listing


def test_id_change_reloads(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "a.pdf")))
    (old,) = msg.attachments
    msg.id = "MOVED"  # Graph gives a moved message a new id
    transport.add(_listing(file_json("NEW1", "a.pdf")))
    (new,) = msg.attachments
    assert new is not old and new.attachment_id == "NEW1"
    assert transport.requests[-1].path == f"/users/{MAILBOX}/messages/MOVED/attachments"


def test_saved_item_without_account(transport):
    msg = Message(id="MSG1")
    with pytest.raises(ValueError, match="account"):
        msg.attachments  # noqa: B018
    with pytest.raises(ValueError, match="account"):
        msg.attach(FileAttachment("a.txt", b"x"))


# --- reading attachments ------------------------------------------------------------------------


def test_reading_is_lazy_and_content_comes_from_value(transport):
    account = make_account(transport)
    msg = Message.from_graph({"id": "MSG1", "subject": "s", "hasAttachments": True}, account=account)
    assert transport.requests == []
    transport.add(_listing(file_json("ATT1", "a.pdf")))
    (att,) = msg.attachments
    assert isinstance(att, FileAttachment)
    assert (att.name, att.content_type, att.size, att.is_inline) == ("a.pdf", "application/pdf", 2048, False)
    assert att.attachment_id == AttachmentId("ATT1") and att.parent_item is msg
    assert att.last_modified_time.year == 2026
    assert len(transport.requests) == 1

    transport.add_content(b"%PDF-1.7 raw")
    assert att.content == b"%PDF-1.7 raw"
    assert att.content == b"%PDF-1.7 raw"  # kept
    get = transport.requests[-1]
    assert (get.method, get.path, get.mailbox) == ("GET", BASE + "/ATT1/$value", MAILBOX)
    assert len(transport.requests) == 2
    with att.fp as fp:
        assert fp.read(4) == b"%PDF"


def test_listing_follows_next_link(transport):
    msg = saved(transport)
    next_link = "https://graph.microsoft.com/v1.0/users/x/messages/MSG1/attachments?$skiptoken=2"
    transport.add(_listing(file_json("A1", "a"), next_link=next_link))
    transport.add(_listing(file_json("A2", "b")))
    assert [a.attachment_id for a in msg.attachments] == ["A1", "A2"]
    assert transport.requests[1].path == next_link


def test_content_falls_back_to_entity_when_transport_parsed_json(transport):
    """A .json attachment: the transport parses /$value as JSON and the raw bytes are gone."""
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "config.json", contentType="application/json")))
    (att,) = msg.attachments
    raw = b'{"a": 1}'
    transport.add({"a": 1})  # /$value, parsed
    transport.add(file_json("ATT1", "config.json", contentBytes=base64.b64encode(raw).decode(),
                            contentId=None, contentLocation=None))
    assert att.content == raw
    assert transport.requests[-1].path == BASE + "/ATT1"


def test_content_id_is_loaded_with_the_entity(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "logo.png", isInline=True)))
    (att,) = msg.attachments
    transport.add(file_json("ATT1", "logo.png", isInline=True, contentId="logo@x", contentLocation=None,
                            contentBytes=base64.b64encode(b"PNG").decode()))
    assert att.content_id == "logo@x"
    assert att.content_location is None
    assert att.content == b"PNG"  # came with the same GET
    assert len(transport.requests) == 2


def test_content_id_in_listing_needs_no_request(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "logo.png", contentId="cid1", contentLocation="loc")))
    (att,) = msg.attachments
    assert (att.content_id, att.content_location) == ("cid1", "loc")
    assert len(transport.requests) == 1


def test_local_content_id_override_survives_the_detail_load(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "logo.png")))
    (att,) = msg.attachments
    att.content_id = "mine"
    transport.add(file_json("ATT1", "logo.png", contentId="theirs", contentLocation="L",
                            contentBytes=base64.b64encode(b"x").decode()))
    assert att.content_location == "L"
    assert att.content_id == "mine"


def test_entity_without_content_bytes_raises(transport):
    msg = saved(transport)
    transport.add(_listing(file_json("ATT1", "x.json")))
    (att,) = msg.attachments
    transport.add({"parsed": True}).add(file_json("ATT1", "x.json"))
    with pytest.raises(EwsGraphError, match="contentBytes"):
        att.content  # noqa: B018


def test_listing_403_is_missing_mail_read(transport):
    msg = saved(transport)
    transport.add({"error": {"code": "ErrorAccessDenied"}}, status=403)
    with pytest.raises(MissingPermission) as info:
        msg.attachments  # noqa: B018
    assert info.value.required == ("Mail.Read",)


def test_item_and_reference_attachments_are_listed(transport):
    msg = saved(transport)
    transport.add(_listing(
        {"@odata.type": "#microsoft.graph.itemAttachment", "id": "IT1", "name": "Fwd: report",
         "contentType": "message/rfc822", "size": 51234, "isInline": False,
         "lastModifiedDateTime": "2026-11-08T10:00:00.1234567Z"},
        {"@odata.type": "#microsoft.graph.referenceAttachment", "id": "REF1", "name": "plan.docx",
         "contentType": None, "size": 300, "isInline": False},
        file_json("F1", "a.pdf"),
    ))
    item_att, file_att, ref_att = msg.attachments  # exchangelib's order: items, files; Graph-only kinds last
    assert type(item_att) is ItemAttachment
    assert (item_att.name, item_att.size, item_att.attachment_id) == ("Fwd: report", 51234, "IT1")
    with pytest.raises(UnsupportedField):
        item_att.content_id  # noqa: B018
    assert "ItemAttachment" in repr(item_att)
    assert type(ref_att) is Attachment and ref_att.graph_type == "#microsoft.graph.referenceAttachment"
    assert not isinstance(ref_att, FileAttachment)
    assert isinstance(file_att, FileAttachment)
    assert len(transport.requests) == 1  # nothing crashed, the item is not read until asked for
    assert msg._attachments_to_send() == []  # they are on the server already
    with pytest.raises(UnsupportedFeature, match="referenceAttachment"):
        unsaved(transport).attach(ref_att)


def test_attached_items_come_before_files_as_in_exchangelib(transport):
    # exchangelib reads <t:Attachments> kind by kind: every ItemAttachment, then every FileAttachment
    item_json = {"@odata.type": "#microsoft.graph.itemAttachment", "contentType": "message/rfc822",
                 "size": 900, "isInline": False}
    msg = saved(transport)
    transport.add(_listing(
        file_json("F1", "first.txt"),
        {**item_json, "id": "IT1", "name": "one"},
        file_json("F2", "second.txt"),
        {**item_json, "id": "IT2", "name": "two"},
    ))
    assert [att.name for att in msg.attachments] == ["one", "two", "first.txt", "second.txt"]


def test_an_expanded_attachment_list_is_in_exchangelib_order(transport):
    entry = {"id": "MSG1", "subject": "s", "attachments": [
        file_json("F1", "a.txt"),
        {"@odata.type": "#microsoft.graph.itemAttachment", "id": "IT1", "name": "fwd", "size": 9},
    ]}
    msg = Message.from_graph(entry, account=make_account(transport), folder=None)
    assert [type(att).__name__ for att in msg.attachments] == ["ItemAttachment", "FileAttachment"]


def test_missing_odata_type_reads_as_file_attachment(transport):
    msg = saved(transport)
    entry = file_json("F1", "a.pdf")
    del entry["@odata.type"]
    transport.add(_listing(entry))
    assert isinstance(msg.attachments[0], FileAttachment)


def test_expanded_attachments_in_from_graph(transport):
    account = make_account(transport)
    msg = Message.from_graph(
        {"id": "MSG1", "attachments": [file_json("A1", "a.txt", contentBytes=base64.b64encode(b"hi").decode(),
                                                 contentId=None, contentLocation=None)]},
        account=account,
    )
    (att,) = msg.attachments
    assert att.content == b"hi" and att.content_id is None
    assert transport.requests == []


def test_foreign_attachment_is_copied(transport):
    source = saved(transport, "SRC")
    transport.add(_listing(file_json("S1", "a.pdf")))
    (original,) = source.attachments
    transport.add(file_json("S1", "a.pdf", contentId="c", contentLocation=None,
                            contentBytes=base64.b64encode(b"data").decode()))
    target = unsaved(transport)
    target.attach(original)
    (copy,) = target.attachments
    assert copy is not original
    assert (copy.name, copy.content, copy.content_id, copy.attachment_id) == ("a.pdf", b"data", "c", None)
    assert copy.parent_item is target and original.parent_item is source
    assert original.attachment_id == "S1"


def test_foreign_attachment_appended_directly_is_copied_when_taken(transport):
    other = unsaved(transport)
    original = FileAttachment("a.txt", b"x")
    other.attach(original)
    target = unsaved(transport)
    target.attachments.append(original)
    (taken,) = target._attachments_to_send()
    assert taken is not original and taken.content == b"x" and taken.parent_item is target
    assert target.attachments == [taken]


# --- model details ------------------------------------------------------------------------------


def test_attachment_id_is_a_str_with_id():
    att = FileAttachment("a", b"x", attachment_id="AAMk=")
    assert att.attachment_id == "AAMk=" and att.attachment_id.id == "AAMk="
    assert att.attachment_id.root_id is None and repr(att.attachment_id) == "AttachmentId('AAMk=')"
    with pytest.raises(TypeError):
        FileAttachment("a", b"x", attachment_id=123)
    with pytest.raises(ValueError):
        AttachmentId("")


def test_is_contact_photo_has_no_graph_equivalent():
    with pytest.raises(UnsupportedField):
        FileAttachment("a", b"x").is_contact_photo  # noqa: B018
    with pytest.raises(UnsupportedFeature):
        FileAttachment("a", b"x", is_contact_photo=True)
    assert FileAttachment("a", b"x", is_contact_photo=False).content == b"x"


def test_local_attachment_never_requests(transport):
    att = FileAttachment("a.txt", b"x", content_id="cid", content_location="loc")
    assert (att.content, att.content_id, att.content_location) == (b"x", "cid", "loc")
    assert repr(att) == (
        "FileAttachment(name='a.txt', content_type=None, size=None, is_inline=False, attachment_id=None)"
    )
    with FileAttachment("e.txt", b"").fp as fp:
        assert fp.read() == b""
    assert transport.requests == []


def test_fp_without_content_raises():
    with pytest.raises(ValueError, match="no content"):
        with FileAttachment("e.txt").fp:
            pass


def test_download_needs_a_saved_parent():
    att = FileAttachment("a", attachment_id="X")
    with pytest.raises(ValueError, match="account"):
        att.content  # noqa: B018
    att.parent_item = Message(account=make_account(None), id=None)
    with pytest.raises(ValueError, match="no id"):
        att.content  # noqa: B018


def test_attachments_is_not_a_graph_field():
    with pytest.raises(UnsupportedField):
        Message.get_field("attachments")
    # ...but the property wins over the unsupported-field guard on instances
    assert Message().attachments == []


def test_plan_sizes_through_the_mixin(transport):
    """PLAN.md "План тестов": 1 KB, 2.9 MB and 10 MB, attached to a saved draft."""
    msg = saved(transport)
    small, medium, large = FileAttachment("1k", data(1024)), FileAttachment("2.9m", data(2_900_000)), \
        FileAttachment("10m", data(10_000_000))
    transport.add({"id": "S"}, status=201).add({"id": "M"}, status=201)
    transport.session().accepted(3_932_160).accepted(7_864_320).created("L")
    msg.attach(small, medium, large)
    assert [a.attachment_id for a in (small, medium, large)] == ["S", "M", "L"]
    assert [r.method for r in transport.requests] == ["POST", "POST", "POST", "PUT", "PUT", "PUT"]
    assert msg._attachment_state().items == [small, medium, large]
