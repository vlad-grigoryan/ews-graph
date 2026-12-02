"""CalendarItem.attachments, attach() and detach(), and save() of an event with attachments. Offline.

What Graph does with event attachments was checked on a tenant 14.11.2026 (ewsgraph.items._calendar
docstring): POST /events drops inline attachments; /events/{id}/attachments takes files (POST, upload
session) and items; an invitation carries the attachments the event has when Graph sends it; adding
or deleting an attachment of a meeting mails nobody.
"""

import warnings

import pytest
from att_support import UPLOAD_URL, file_json
from att_support import Mock as AttMock

from ewsgraph import Attendee, Mailbox
from ewsgraph.attachments import SESSION_THRESHOLD, FileAttachment, ItemAttachment
from ewsgraph.attachments._models import ATTACHED, PENDING, UNCONFIRMED
from ewsgraph.errors import (
    MissingPermission,
    TransportError,
    UnconfirmedAttachmentError,
    UnsupportedFeature,
    UnsupportedField,
)
from ewsgraph.fields import UTC, EWSDateTime
from ewsgraph.items import SEND_TO_ALL_AND_SAVE_COPY, CalendarItem, Message
from ewsgraph.testing.fixtures import MAILBOX, make_account

EVENTS = f"/users/{MAILBOX}/events"
CALENDAR_EVENTS = f"/users/{MAILBOX}/calendar/events"
START = EWSDateTime(2026, 12, 10, 9, 0, tzinfo=UTC)
END = EWSDateTime(2026, 12, 10, 9, 30, tzinfo=UTC)
GUEST = {"type": "required", "emailAddress": {"address": "guest@example.com"}}


@pytest.fixture
def transport():
    return AttMock()


def saved_event(transport, **extra):
    data = {"id": "EV1", "changeKey": "ck1", "subject": "Planning", "isAllDay": False,
            "start": {"dateTime": "2026-12-10T09:00:00.0000000", "timeZone": "UTC"},
            "end": {"dateTime": "2026-12-10T09:30:00.0000000", "timeZone": "UTC"},
            "organizer": {"emailAddress": {"address": MAILBOX}}, "attendees": [], **extra}
    return CalendarItem.from_graph(data, account=make_account(transport))


def new_event(transport, **extra):
    return CalendarItem(account=make_account(transport), subject="Planning", start=START, end=END, **extra)


def guest():
    return [Attendee(Mailbox(email_address="guest@example.com"))]


def calls(transport):
    return [(r.method, r.path) for r in transport.requests]


def created(attachment_id, name="a.txt"):
    return {**file_json(attachment_id, name), "size": 150}


# --- reading ------------------------------------------------------------------------------------


def test_a_saved_event_lists_its_attachments_items_first(transport):
    event = saved_event(transport)
    transport.add({"value": [
        file_json("F1", "agenda.pdf"),
        {"@odata.type": "#microsoft.graph.itemAttachment", "id": "IT1", "name": "brief", "size": 2000},
    ]})
    assert [type(a).__name__ for a in event.attachments] == ["ItemAttachment", "FileAttachment"]
    assert calls(transport) == [("GET", f"{EVENTS}/EV1/attachments")]
    event.attachments  # noqa: B018 - read once, kept
    assert len(transport.requests) == 1


def test_a_file_of_an_event_loads_from_the_event(transport):
    event = saved_event(transport)
    transport.add({"value": [file_json("F1", "agenda.pdf")]})
    (att,) = event.attachments
    transport.add_content(b"agenda")
    assert att.content == b"agenda"
    assert calls(transport)[-1] == ("GET", f"{EVENTS}/EV1/attachments/F1/$value")


def test_an_expanded_event_needs_no_listing(transport):
    event = CalendarItem.from_graph(
        {"id": "EV1", "subject": "s", "attachments": [file_json("F1", "a.pdf")]},
        account=make_account(transport),
    )
    assert [a.name for a in event.attachments] == ["a.pdf"]
    assert transport.requests == []


def test_an_attached_event_without_attachments_has_an_empty_list(transport):
    inner = CalendarItem(subject="inner")  # an item attached to another: no id, no account
    assert inner.attachments == []


def test_refresh_lists_the_attachments_again(transport):
    event = saved_event(transport)
    transport.add({"value": [file_json("F1", "a.pdf")]})
    event.attachments  # noqa: B018
    transport.add({"id": "EV1", "subject": "Planning", "changeKey": "ck2"})
    event.refresh()
    transport.add({"value": [file_json("F1", "a.pdf"), file_json("F2", "b.pdf")]})
    assert [a.name for a in event.attachments] == ["a.pdf", "b.pdf"]


def test_reading_needs_calendars_read(transport):
    event = saved_event(transport)
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        event.attachments  # noqa: B018
    assert info.value.required == ("Calendars.Read",)


def test_attachments_is_still_not_a_selectable_field():
    with pytest.raises(UnsupportedField) as info:
        CalendarItem.get_field("attachments")
    assert "item.attachments" in info.value.reason


# --- a saved event: attach() and detach() act at once, and mail nobody ------------------------------


def test_attach_to_a_saved_meeting_posts_at_once_without_mail_checks(transport):
    event = saved_event(transport, attendees=[GUEST])
    transport.add(created("F9"), status=201)
    att = FileAttachment(name="a.txt", content=b"hello")
    event.attach(att)
    assert calls(transport) == [("POST", f"{EVENTS}/EV1/attachments")]  # no isOrganizer check: no mail
    assert transport.requests[0].json["contentBytes"] == "aGVsbG8="
    assert (att.attachment_id, att._state) == ("F9", ATTACHED)


def test_detach_from_a_saved_event_deletes_at_once(transport):
    event = saved_event(transport)
    transport.add({"value": [file_json("F1", "a.pdf")]})
    (att,) = event.attachments
    transport.add(None, status=204)
    event.detach(att)
    assert calls(transport)[-1] == ("DELETE", f"{EVENTS}/EV1/attachments/F1")
    assert event.attachments == []


def test_a_large_file_goes_by_upload_session_on_the_event(transport):
    event = saved_event(transport)
    transport.session().created("BIG")
    att = FileAttachment(name="big.bin", content=bytes(SESSION_THRESHOLD))
    event.attach(att)
    assert calls(transport) == [
        ("POST", f"{EVENTS}/EV1/attachments/createUploadSession"), ("PUT", UPLOAD_URL),
    ]
    assert att.attachment_id == "BIG"


def test_an_item_can_be_attached_to_an_event(transport):
    event = saved_event(transport)
    transport.add({"@odata.type": "#microsoft.graph.itemAttachment", "id": "IT9", "name": "note"}, status=201)
    event.attach(ItemAttachment(name="note", item=Message(subject="note")))
    body = transport.requests[0].json
    assert body["item"]["@odata.type"] == "#microsoft.graph.message" and body["name"] == "note"


def test_changing_attachments_needs_calendars_readwrite(transport):
    event = saved_event(transport)
    transport.add({"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}, status=403)
    with pytest.raises(MissingPermission) as info:
        event.attach(FileAttachment(name="a.txt", content=b"x"))
    assert info.value.required == ("Calendars.ReadWrite",)


def test_an_occurrence_is_resolved_before_attaching(transport, monkeypatch):
    master = saved_event(transport, type="seriesMaster")
    occurrence = master.occurrence(2)

    def resolve():
        occurrence.id, occurrence._occurrence_of = "OCC2", None

    monkeypatch.setattr(occurrence, "_resolve_occurrence", resolve)
    transport.add(created("F1"), status=201)
    occurrence.attach(FileAttachment(name="a.txt", content=b"x"))
    assert calls(transport) == [("POST", f"{EVENTS}/OCC2/attachments")]


# --- save() of a new event ----------------------------------------------------------------------


def test_a_new_event_is_created_first_then_its_attachments(transport):
    att = FileAttachment(name="a.txt", content=b"hello")
    event = new_event(transport, attachments=[att])
    transport.add({"id": "NEW", "changeKey": "ck"}, status=201).add(created("F1"), status=201)
    event.save()
    assert calls(transport) == [("POST", CALENDAR_EVENTS), ("POST", f"{EVENTS}/NEW/attachments")]
    assert "attachments" not in transport.requests[0].json  # Graph would drop them silently
    assert (att.attachment_id, att._state) == ("F1", ATTACHED)
    assert event.attachments == [att] and len(transport.requests) == 2  # known: no listing


def test_a_new_event_without_attachments_reads_none_without_a_request(transport):
    transport.add({"id": "NEW"}, status=201)
    event = new_event(transport).save()
    assert event.attachments == [] and len(transport.requests) == 1


def test_a_new_meeting_invites_after_its_attachments(transport):
    event = new_event(transport, required_attendees=guest(),
                      attachments=[FileAttachment(name="agenda.txt", content=b"agenda")])
    transport.add({"id": "NEW", "changeKey": "ck"}, status=201)
    transport.add(created("F1", "agenda.txt"), status=201)
    transport.add({"id": "NEW", "changeKey": "ck2"})
    event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert calls(transport) == [
        ("POST", CALENDAR_EVENTS), ("POST", f"{EVENTS}/NEW/attachments"), ("PATCH", f"{EVENTS}/NEW"),
    ]
    create, _, patch = transport.requests
    assert "attendees" not in create.json  # Graph would invite at once, without the attachments
    assert patch.json == {"attendees": [GUEST]}
    assert event.changekey == "ck2"
    event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert len(transport.requests) == 3  # nothing left to change


def test_a_meeting_without_attachments_is_still_one_request(transport):
    transport.add({"id": "NEW"}, status=201)
    new_event(transport, required_attendees=guest()).save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert calls(transport) == [("POST", CALENDAR_EVENTS)]
    assert transport.requests[0].json["attendees"] == [GUEST]


def test_a_new_meeting_with_attachments_still_needs_the_send_option(transport):
    event = new_event(transport, required_attendees=guest(),
                      attachments=[FileAttachment(name="a.txt", content=b"x")])
    with pytest.raises(UnsupportedFeature, match="would send invitations"):
        event.save()
    assert transport.requests == []


def test_attachments_are_checked_before_the_event_is_created(transport):
    event = new_event(transport, attachments=[FileAttachment(name="empty.txt")])
    with pytest.raises(ValueError, match="has no content"):
        event.save()
    assert transport.requests == []


def test_a_failed_attachment_leaves_the_event_and_save_finishes_it(transport):
    att = FileAttachment(name="agenda.txt", content=b"agenda")
    event = new_event(transport, required_attendees=guest(), attachments=[att])
    transport.add({"id": "NEW"}, status=201)
    transport.add({"error": {"code": "ErrorInvalidRequest", "message": "bad"}}, status=400)
    with pytest.warns(UserWarning, match="attendees may not be on it yet, nor invited"), \
            pytest.raises(TransportError):
        event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert event.id == "NEW" and att._state == PENDING
    assert calls(transport)[-1] == ("POST", f"{EVENTS}/NEW/attachments")  # no attendees: nobody invited

    transport.add({"isOrganizer": True, "attendees": []})
    with pytest.raises(UnsupportedFeature, match="meeting update"):
        event.save()  # inviting now still needs the send option
    transport.add(created("F1", "agenda.txt"), status=201).add({"id": "NEW"})
    event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert calls(transport)[-2:] == [("POST", f"{EVENTS}/NEW/attachments"), ("PATCH", f"{EVENTS}/NEW")]
    assert transport.requests[-1].json == {"attendees": [GUEST]}
    assert att._state == ATTACHED


def test_an_appointment_with_a_failed_attachment_warns_without_attendee_talk(transport):
    event = new_event(transport, attachments=[FileAttachment(name="a.txt", content=b"x")])
    transport.add({"id": "NEW"}, status=201)
    transport.add({"error": {"code": "ErrorInvalidRequest", "message": "bad"}}, status=400)
    with warnings.catch_warnings(record=True) as seen, pytest.raises(TransportError):
        warnings.simplefilter("always")
        event.save()
    (warning,) = seen
    assert "was created" in str(warning.message) and "attendees" not in str(warning.message)


# --- save() of a saved event --------------------------------------------------------------------


def test_an_update_uploads_pending_attachments_before_its_patch(transport):
    event = saved_event(transport, attendees=[GUEST])
    transport.add({"value": []})
    event.attachments.append(FileAttachment(name="new.txt", content=b"new"))  # queued, as in exchangelib
    event.subject = "Planning v2"
    transport.add(created("F1", "new.txt"), status=201).add({"id": "EV1", "changeKey": "ck2"})
    event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert calls(transport)[1:] == [("POST", f"{EVENTS}/EV1/attachments"), ("PATCH", f"{EVENTS}/EV1")]


def test_a_refused_update_uploads_nothing(transport):
    event = saved_event(transport, attendees=[GUEST])
    transport.add({"value": []})
    event.attachments.append(FileAttachment(name="new.txt", content=b"new"))
    event.subject = "Planning v2"
    transport.add({"isOrganizer": True, "attendees": [GUEST]})
    with pytest.raises(UnsupportedFeature, match="meeting update"):
        event.save()
    assert [m for m, _ in calls(transport)] == ["GET", "GET"]  # the listing and the organizer check


def test_an_unconfirmed_attachment_stops_mail_to_attendees(transport):
    event = saved_event(transport, attendees=[GUEST])
    lost = TransportError("read timeout")
    lost.outcome_unknown = True
    transport.add_error(lost)
    att = FileAttachment(name="a.txt", content=b"x")
    with pytest.raises(TransportError):
        event.attach(att)
    assert att._state == UNCONFIRMED
    event.subject = "Planning v2"
    with pytest.raises(UnconfirmedAttachmentError):
        event.save(send_meeting_invitations=SEND_TO_ALL_AND_SAVE_COPY)
    assert calls(transport) == [("POST", f"{EVENTS}/EV1/attachments")]
    event.categories = ["Red"]
    event.subject = "Planning"  # a personal change only: nobody is mailed, so it goes through
    transport.add({"id": "EV1"})
    event.save()
    assert calls(transport)[-1] == ("PATCH", f"{EVENTS}/EV1")
