"""Serial integration checks. All network access is gated by live_config."""
from __future__ import annotations

import datetime as dt
import os
import subprocess
import sys
import time
import uuid

import pytest
from helpers import poll

from ewsgraph import (
    UTC,
    Body,
    CalendarItem,
    EWSDate,
    EWSDateTime,
    FileAttachment,
    HTMLBody,
    ItemAttachment,
    Mailbox,
    Message,
    Q,
    errors,
)
from ewsgraph.contracts import GraphRequest
from ewsgraph.fields import MONDAY, WEDNESDAY
from ewsgraph.folders import Calendar, Folder, WellKnownFolder
from ewsgraph.items import MOVE_TO_DELETED_ITEMS, SAVE_ONLY, SOFT_DELETE, MeetingRequest
from ewsgraph.recurrence import DeletedOccurrence, Recurrence, WeeklyPattern
from ewsgraph.testing.live import live_account

pytestmark = pytest.mark.live


def found(folder, subject):
    return list(folder.filter(subject=subject))


def send_self(account, subject, attachments=None):
    Message(account=account, subject=subject, body="ewsgraph live test",
            to_recipients=[account.primary_smtp_address], attachments=attachments).send()
    return poll(lambda: found(account.inbox, subject))[0]


@pytest.mark.parametrize("action", ["delete", "soft_delete", "move_to_trash"])
def test_delivery_move_and_delete(run, action):
    account, folder, prefix, obs = run
    subject = prefix + "-" + action
    item = send_self(account, subject)
    assert found(account.inbox, subject)
    before = item.id
    item.move(folder)
    moved = item.id
    assert found(folder, subject)
    record = obs.setdefault("actions", {})[action] = {"move_changed_id": before != moved}
    if action == "soft_delete":
        obs["soft_delete_attempted"] = True
    getattr(item, action)()
    locations = {}
    candidates = [("test_folder", folder), ("deleteditems", account.trash),
                  ("recoverableitemsdeletions", WellKnownFolder(account, "recoverableitemsdeletions"))]
    for name, candidate in candidates:
        try:
            matches = found(candidate, subject)
            locations[name] = len(matches)
            for match in matches:
                match.delete()
        except errors.EWSError as exc:
            locations[name] = {"error_type": type(exc).__name__, "status": getattr(exc, "status", None),
                               "code": getattr(exc, "code", None)}
    record["locations_after_action"] = locations
    assert locations["test_folder"] == 0


@pytest.mark.parametrize("size", [1024, 2_900_000, 10_000_000])
def test_attachment_roundtrip(run, size):
    account, _, prefix, obs = run
    content = (bytes(range(256)) * (size // 256 + 1))[:size]
    item = send_self(account, f"{prefix}-attachment-{size}",
                     [FileAttachment(name=f"{prefix}-{size}.bin", content=content)])
    attachments = item.attachments
    assert len(attachments) == 1
    assert attachments[0].content == content
    obs.setdefault("attachments", {})[str(size)] = {"content_equal": True}


def test_paging_and_filters(run):
    account, folder, prefix, obs = run
    for i in range(251):
        Message(account=account, folder=folder, subject=f"{prefix}-page-{i:03d}").save()
    rows = list(folder.filter(subject__startswith=prefix + "-page-"))
    obs["paging"] = {"expected": 251, "actual": len(rows), "unique_ids": len({m.id for m in rows})}
    assert len(rows) == len({m.id for m in rows}) == 251
    # Compare identical Graph queries except for the FILETIME floor, avoiding compiler-injected floors.
    counts = {}
    base = f"startswith(subject,'{prefix}-page-')"
    for field in ("receivedDateTime", "createdDateTime", "lastModifiedDateTime"):
        pair = []
        for condition in (base, f"{base} and {field} ge 1601-01-01T00:00:00Z"):
            req = GraphRequest("GET", folder.collection_path, params={"$filter": condition, "$select": "id",
                               "$top": "100"}, mailbox=account.primary_smtp_address)
            pair.append(len(list(account.transport.paginate(req))))
        counts[field] = pair
        obs["floor_counts"] = counts
        assert pair[0] == pair[1]


def test_sender_filter_and_folder_case(run):
    account, folder, prefix, obs = run
    subject = prefix + "-sender"
    send_self(account, subject)
    matches = list(account.inbox.filter(subject=subject, sender=account.primary_smtp_address))
    obs["sender_filter"] = {"matches": len(matches)}
    assert matches
    assert (account.msg_folder_root / prefix).id == folder.id
    try:
        different_case = (account.msg_folder_root / prefix.upper()).id == folder.id
    except errors.ErrorFolderNotFound:
        different_case = False
    obs["folder_name_case_insensitive"] = different_case


def test_nosend_permission(run, live_config):
    if not (live_config.nosend_client_id and live_config.nosend_client_secret):
        pytest.skip("Optional no-send app is not configured")
    account = live_account(live_config, nosend=True)
    try:
        with pytest.raises(errors.MissingPermission) as exc:
            Message(account=account, subject=run[2] + "-nosend", body="test",
                    to_recipients=[account.primary_smtp_address]).send()
        run[3]["nosend"] = {"error_type": type(exc.value).__name__, "required": list(exc.value.required),
                            "has_hint": bool(exc.value.hint)}
        assert "Mail.Send" in exc.value.required
    finally:
        account.config.transport.close()


def test_out_of_scope(run, live_config):
    if not live_config.out_of_scope_mailbox:
        pytest.skip("Optional out-of-scope mailbox is not configured")
    account = live_account(live_config, mailbox=live_config.out_of_scope_mailbox)
    item = Message(account=account, subject=run[2] + "-scope")
    try:
        with pytest.raises(errors.ErrorAccessDenied) as exc:
            item.save()
        run[3]["out_of_scope"] = {"error_type": type(exc.value).__name__, "status": exc.value.status,
                                  "has_hint": bool(getattr(exc.value, "hint", ""))}
        assert getattr(exc.value, "hint", "")
    finally:
        if item.id:
            item.delete()
        account.config.transport.close()


def test_calendar_roundtrip(run):
    """Create, find, update and delete events without attendees (so Graph mails nobody); sensitivity
    written, filtered and changed, uid read back."""
    account, _, prefix, obs = run
    utc = dt.timezone.utc
    start = EWSDateTime(2026, 12, 3, 9, 30, tzinfo=utc)
    timed = CalendarItem(account=account, folder=account.calendar, subject=prefix + "-timed", start=start,
                         end=start + dt.timedelta(minutes=45), location="Room 7",
                         body=Body("line 1\n\tline 2"), sensitivity="Private", is_response_requested=False)
    all_day = CalendarItem(account=account, subject=prefix + "-allday", is_all_day=True,
                           start=EWSDate(2026, 12, 4), end=EWSDate(2026, 12, 5))
    created = []
    try:
        for item in (timed, all_day):
            item.save()
            created.append(item)
        window = account.calendar.view(
            EWSDateTime(2026, 12, 3, tzinfo=utc), EWSDateTime(2026, 12, 6, tzinfo=utc)
        )
        found = {i.subject: i for i in window.filter(subject__startswith=prefix).order_by("start")}
        assert list(found) == [prefix + "-timed", prefix + "-allday"]
        assert found[prefix + "-timed"].start == start and found[prefix + "-timed"].location == "Room 7"
        assert found[prefix + "-timed"].body == "line 1\n\tline 2"  # exact text, not Graph's HTML
        assert (found[prefix + "-allday"].start, found[prefix + "-allday"].end) == (
            EWSDate(2026, 12, 4), EWSDate(2026, 12, 5))
        overlap = account.calendar.filter(start__lt=start + dt.timedelta(minutes=1), end__gt=start,
                                          subject__startswith=prefix)
        assert [i.subject for i in overlap] == [prefix + "-timed"]
        timed_found, all_day_found = found[prefix + "-timed"], found[prefix + "-allday"]
        assert (timed_found.sensitivity, all_day_found.sensitivity) == ("Private", "Normal")
        assert (timed_found.is_response_requested, all_day_found.is_response_requested) == (False, True)
        assert timed_found.is_online_meeting is False
        private = account.calendar.filter(sensitivity="Private", subject__startswith=prefix)
        assert [i.subject for i in private] == [prefix + "-timed"]
        assert isinstance(found[prefix + "-timed"].uid, str) and found[prefix + "-timed"].uid
        item = found[prefix + "-timed"]
        item.subject = prefix + "-timed-renamed"
        item.sensitivity = "Normal"
        item.save()
        assert (item.refresh().subject, item.sensitivity) == (prefix + "-timed-renamed", "Normal")
        obs["calendar"] = {"view": len(found), "updated": True}
    finally:
        for item in created:
            if item.id:
                item.delete()
    assert account.calendar.filter(subject__startswith=prefix).count() == 0


def test_recurring_series_roundtrip(run):
    """A weekly series without attendees: occurrences in view(), one modified, one deleted, and the
    master's occurrence fields."""
    account, _, prefix, obs = run
    utc = dt.timezone.utc
    start = EWSDateTime(2026, 12, 14, 8, tzinfo=utc)  # a Monday
    master = CalendarItem(
        account=account, folder=account.calendar, subject=prefix + "-series", start=start,
        end=start + dt.timedelta(minutes=30),
        recurrence=Recurrence(pattern=WeeklyPattern(interval=1, weekdays=[MONDAY, WEDNESDAY]),
                              start=start.date(), number=4),
    )
    try:
        master.save()
        window = (EWSDateTime(2026, 12, 13, tzinfo=utc), EWSDateTime(2026, 12, 27, tzinfo=utc))
        view = account.calendar.view(*window).filter(subject__startswith=prefix)
        occurrences = list(view.order_by("start"))
        assert [o.start.day for o in occurrences] == [14, 16, 21, 23]
        assert {(o.type, o.is_recurring) for o in occurrences} == {("Occurrence", True)}
        assert occurrences[0].recurring_master().id == master.id
        second = master.occurrence(2)
        second.refresh()
        assert second.start == start + dt.timedelta(days=2)
        second.subject = prefix + "-series-moved"
        second.save()
        master.occurrence(3).delete()
        master.refresh()
        assert master.type == "RecurringMaster" and not master.is_recurring
        assert str(master.recurrence.boundary) == "Starts on 2026-12-14 and occurs 4 time(s)"
        assert master.deleted_occurrences == [DeletedOccurrence(start=start + dt.timedelta(days=7))]
        (modified,) = master.modified_occurrences
        assert modified.original_start == start + dt.timedelta(days=2)
        assert (master.first_occurrence.start, master.last_occurrence.start) == (
            start, start + dt.timedelta(days=9))
        with pytest.raises(errors.ErrorCalendarOccurrenceIsDeletedFromRecurrence):
            master.occurrence(3).refresh()
        obs["series"] = {"occurrences": len(occurrences), "modified": 1, "deleted": 1}
    finally:
        if master.id:
            master.delete()
    assert account.calendar.filter(subject__startswith=prefix).count() == 0


def test_other_calendar_roundtrip(run):
    """Create a calendar, put an event in it, find both, rename the calendar and delete it."""
    account, _, prefix, obs = run
    utc = dt.timezone.utc
    cal = Calendar(parent=account.calendar, name=prefix + "-cal")
    try:
        cal.save()
        start = EWSDateTime(2026, 12, 15, 10, tzinfo=utc)
        CalendarItem(account=account, folder=cal, subject=prefix + "-in-cal", start=start,
                     end=start + dt.timedelta(hours=1)).save()
        found_cal = poll(lambda: [c for c in account.calendar.children if c.name == prefix + "-cal"])[0]
        assert (account.calendar / (prefix + "-CAL")).id == found_cal.id == cal.id
        assert [i.subject for i in found_cal.all()] == [prefix + "-in-cal"]
        assert account.calendar.filter(subject__startswith=prefix).count() == 0  # not in the default one
        cal.name = prefix + "-cal-renamed"
        cal.save()
        assert cal.refresh().name == prefix + "-cal-renamed"
        obs["other_calendar"] = {"events": 1, "renamed": True}
    finally:
        if cal.id:
            cal.delete()
    assert not [c for c in account.calendar.children if c.name.startswith(prefix)]


def test_filter_lookups(run):
    """contains / i* / exact / exclude / ~Q / categories / body on two messages whose subjects differ
    only in case (Graph ignores case; ewsgraph checks it where exchangelib matches case)."""
    account, _, prefix, obs = run
    for subject in (prefix + "-filter-CASE", prefix + "-filter-case"):
        Message(account=account, subject=subject, body="ewsgraph live test",
                to_recipients=[account.primary_smtp_address]).send()
    # subject= ignores case (EWS IsEqualTo), so each message is found by subject__exact
    upper = poll(lambda: list(account.inbox.filter(subject__exact=prefix + "-filter-CASE")))[0]
    lower = poll(lambda: list(account.inbox.filter(subject__exact=prefix + "-filter-case")))[0]
    for attempt in range(3):  # Exchange may still touch a just-delivered message: 412, change key
        try:
            lower.categories = ["ewsgraph-live-category"]
            lower.save(update_fields=["categories"])
            break
        except errors.GraphHTTPError as exc:
            if exc.status != 412 or attempt == 2:
                raise
            time.sleep(3)
    inbox = account.inbox
    mine = inbox.filter(subject__istartswith=prefix + "-filter-")  # other tests' mail has the prefix too

    def ids(qs):
        return sorted(m.id for m in qs)

    assert ids(mine.filter(subject__contains="-filter-CASE")) == [upper.id]
    assert ids(mine.filter(subject__icontains="-FILTER-case")) == sorted([upper.id, lower.id])
    assert ids(inbox.filter(subject__exact=prefix + "-filter-case")) == [lower.id]
    assert ids(inbox.filter(subject__iexact=prefix.upper() + "-FILTER-CASE")) == sorted([upper.id, lower.id])
    assert ids(inbox.filter(subject=prefix + "-FILTER-CASE")) == sorted([upper.id, lower.id])  # EWS EQ
    assert ids(mine.exclude(subject__contains="CASE")) == [lower.id]
    assert ids(mine.filter(~Q(subject__contains="case") | Q(is_read=True))) == [upper.id]
    assert mine.filter(subject__contains="-filter-CASE").count() == 1
    newest_first = list(mine.filter(subject__contains="-filter-").order_by("-datetime_received"))
    assert sorted(m.id for m in newest_first) == sorted([upper.id, lower.id])  # delivery order varies
    assert newest_first[0].datetime_received >= newest_first[1].datetime_received
    poll(lambda: mine.filter(categories__contains=["EWSGRAPH-LIVE-CATEGORY"]).count() == 1)
    assert ids(mine.filter(categories__contains="live-category")) == [lower.id]
    assert ids(mine.exclude(categories__exists=True)) == [upper.id]
    assert mine.filter(body__contains="LIVE TEST").count() == 2  # content index: any case
    assert ids(mine.filter(message_id=lower.message_id)) == [lower.id]
    assert account.calendar.filter(subject__contains=prefix).exclude(categories="x").count() == 0
    obs["filter_lookups"] = {"checked": True}


def test_search_query_strings(run):
    """filter("query string") as Graph's $search: order_by(), slices and count() done here; a query
    string combined with lookups is refused as in exchangelib; no $search on the calendar."""
    account, _, prefix, obs = run
    # a word of this test only: every message of the run shares the prefix
    token = "s" + uuid.uuid4().hex[:16]
    alpha = send_self(account, f"{prefix}-search {token} Alpha")
    beta = send_self(account, f"{prefix}-search {token} beta")
    inbox = account.inbox

    def search(query):
        return list(inbox.filter(query))

    poll(lambda: len(search(f"subject:{token}")) == 2)  # the content index lags behind delivery
    newest_first = search(f"subject:{token}")
    assert {m.id for m in newest_first} == {alpha.id, beta.id}
    assert newest_first[0].datetime_sent >= newest_first[1].datetime_sent  # Graph's own order
    by_subject = inbox.filter(f"subject:{token}").order_by("subject")
    assert [m.id for m in by_subject] == [alpha.id, beta.id]  # case ignored: Alpha, beta
    assert [m.id for m in inbox.filter(f"subject:{token}").order_by("-subject")] == [beta.id, alpha.id]
    assert [m.id for m in by_subject[1:]] == [beta.id]
    assert inbox.filter(f"subject:{token}").count() == 2
    assert inbox.filter(f"subject:{token}")[1:].count() == 1
    assert inbox.filter(f"subject:{token} NOT subject:alpha").get().id == beta.id
    assert inbox.filter(f'subject:"{token} beta"').count() == 1
    assert inbox.filter(Q(f"subject:{token}")).exists()
    with pytest.raises(errors.InvalidQuery):
        inbox.filter(f"subject:{token}").filter(is_read=False)
    with pytest.raises(errors.UnsupportedQuery):
        account.calendar.filter(f"subject:{token}")
    obs["search"] = {"checked": True}


def test_item_attachment_roundtrip(run):
    """A message and an event sent as item attachments (inline in sendMail), read back with their
    MIME; a read one copied onto a draft; contentType on POST .../attachments; an item with
    attachments of its own refused before any request (Graph would drop them)."""
    account, _, prefix, obs = run
    start = EWSDateTime(2026, 12, 1, 10, tzinfo=UTC)
    inner = Message(subject=f"{prefix}-inner", body=HTMLBody("<p>inner <b>html</b></p>"),
                    author=Mailbox(name="Some One", email_address="someone@example.com"),
                    to_recipients=[Mailbox(email_address="x@example.com")])
    event = CalendarItem(subject=f"{prefix}-inner-event", start=start, end=start + dt.timedelta(hours=1))
    subject = f"{prefix}-itemattachment"
    item = send_self(account, subject, [ItemAttachment(name="inner-message", item=inner),
                                        ItemAttachment(name="inner-event", item=event)])
    by_name = {att.name: att for att in item.attachments}
    assert set(by_name) == {"inner-message", "inner-event"}
    assert all(type(att) is ItemAttachment for att in by_name.values())
    got = by_name["inner-message"].item
    assert (type(got), got.id, got.folder) == (Message, None, None)
    assert got.subject == f"{prefix}-inner" and "<b>html</b>" in got.body
    assert got.author.email_address == "someone@example.com"
    assert [r.email_address for r in got.to_recipients] == ["x@example.com"]
    assert got.attachments == []
    assert f"Subject: {prefix}-inner".encode() in got.mime_content
    got_event = by_name["inner-event"].item
    assert (type(got_event), got_event.subject) == (CalendarItem, f"{prefix}-inner-event")
    assert (got_event.start, got_event.end) == (start, start + dt.timedelta(hours=1))
    assert f"Subject: {subject}".encode() in item.mime_content

    draft = Message(account=account, folder=account.drafts, subject=f"{prefix}-itemattachment-copy",
                    attachments=[by_name["inner-message"]])
    draft.save()  # POST /messages with the copy inline
    draft.attach(ItemAttachment(name="typed", item=Message(subject=f"{prefix}-typed"),
                                content_type="message/rfc822"))  # POST .../attachments
    stored = {att.name: att for att in found(account.drafts, f"{prefix}-itemattachment-copy")[0].attachments}
    assert stored["inner-message"].item.subject == f"{prefix}-inner"
    assert stored["typed"].item.subject == f"{prefix}-typed"
    assert stored["typed"].content_type == "message/rfc822"

    with_file = Message(subject="has a file", attachments=[FileAttachment("a.txt", b"x")])
    with pytest.raises(errors.UnsupportedFeature, match="drops the attachments"):
        Message(account=account, subject=f"{prefix}-refused", to_recipients=[account.primary_smtp_address],
                attachments=[ItemAttachment(name="x", item=with_file)]).send()
    obs["item_attachments"] = {"message": True, "event": True, "copy": True, "content_type": True}


def test_message_refresh(run):
    """refresh() sees a change made through another object: is_read, categories and the changekey."""
    account, _, prefix, obs = run
    subject = f"{prefix}-refresh"
    first = send_self(account, subject)
    (other,) = found(account.inbox, subject)
    other.is_read, other.categories = True, ["Blue category"]
    other.save(update_fields=["is_read", "categories"])
    assert first.refresh() is first
    assert (first.is_read, first.categories) == (True, ["Blue category"])
    assert first.changekey == other.changekey and first.subject == subject
    obs["message_refresh"] = {"is_read": True, "categories": True, "changekey": True}


def test_extended_property_roundtrip(run):
    """Registered extended properties (String, Integer, StringArray) written on a draft, found by a
    filter on the String one, changed, read back; a filter on the Integer one is refused."""
    from ewsgraph import ExtendedProperty
    from ewsgraph.errors import UnsupportedQuery

    class SourceId(ExtendedProperty):
        distinguished_property_set_id = "PublicStrings"
        property_name = "ewsgraph-live-source"
        property_type = "String"

    class Tags(ExtendedProperty):
        distinguished_property_set_id = "PublicStrings"
        property_name = "ewsgraph-live-tags"
        property_type = "StringArray"

    class FlagStatus(ExtendedProperty):
        property_tag = 0x1090
        property_type = "Integer"

    account, fixture, prefix, obs = run
    names = {"source_id": SourceId, "tags": Tags, "flag_status": FlagStatus}
    for name, prop in names.items():
        Message.register(name, prop)
    try:
        draft = Message(account=account, folder=fixture, subject=f"{prefix}-extended",
                        source_id=f"{prefix}-src", tags=["a", "b"], flag_status=2)
        draft.save()
        (found_draft,) = fixture.filter(source_id=f"{prefix}-src")
        assert (found_draft.subject, found_draft.tags, found_draft.flag_status) == (
            f"{prefix}-extended", ["a", "b"], 2)
        mine = fixture.filter(subject=f"{prefix}-extended")  # other tests leave items in this folder
        assert [m.subject for m in mine.filter(flag_status=2)] == [f"{prefix}-extended"]  # flagged
        found_draft.flag_status = 1
        found_draft.save()
        assert draft.refresh().flag_status == 1 and draft.source_id == f"{prefix}-src"
        # PR_FLAG_STATUS filters through Graph's flag/flagStatus: 1 is complete
        assert [m.subject for m in mine.filter(flag_status=1)] == [f"{prefix}-extended"]
        assert list(mine.filter(flag_status=2)) == [] and len(list(mine.exclude(flag_status=2))) == 1

        class Size(ExtendedProperty):
            property_tag = 0x0E08
            property_type = "Integer"

        Message.register("size_on_disk", Size)
        try:
            with pytest.raises(UnsupportedQuery):  # Graph filters extended properties of type String only
                list(fixture.filter(size_on_disk=1))
            assert draft.refresh().size_on_disk > 0
        finally:
            Message.deregister("size_on_disk")
        obs["extended_properties"] = {"written": 3, "filtered": True, "flag": True, "updated": True}
        draft.delete()
    finally:
        for name in names:
            Message.deregister(name)


def test_rooms(run):
    """account.protocol.get_roomlists() / get_rooms(): the room list and room of setup.ps1 -CreateRooms
    (Graph /places shows a new room list some time after it is created; skipped until then)."""
    from ewsgraph import Room, RoomList

    account, _, _, obs = run
    domain = account.primary_smtp_address.split("@")[1].lower()
    wanted = f"ewsgraph-rooms@{domain}"
    lists = [rl for rl in account.protocol.get_roomlists() if rl.email_address.lower() == wanted]
    if not lists:
        pytest.skip("Graph /places shows no ewsgraph-rooms room list: run setup.ps1 -CreateRooms, then wait")
    (roomlist,) = lists
    assert type(roomlist) is RoomList and roomlist.name == "ewsgraph test rooms"
    rooms = list(account.protocol.get_rooms(roomlist))
    assert [(type(r), r.name, r.email_address.lower()) for r in rooms] == [
        (Room, "ewsgraph test room 1", f"ewsgraph-room-1@{domain}")]
    obs["rooms"] = {"room_lists": 1, "rooms": len(rooms)}


def test_bulk_roundtrip(run):
    """bulk_create / fetch / bulk_update / bulk_move / bulk_copy / QuerySet.delete() / bulk_delete on
    drafts, events and contacts, through Graph's $batch; (id, changekey) pairs are looked up by kind."""
    from ewsgraph import Contact

    account, fixture, prefix, obs = run
    start = EWSDateTime(2026, 12, 9, 9, tzinfo=UTC)
    drafts = account.bulk_create(account.drafts, [Message(subject=f"{prefix}-bulk-{n}") for n in range(3)])
    assert all(type(d) is Message and d.id for d in drafts), drafts
    pairs = [(d.id, d.changekey) for d in drafts]
    fetched = list(account.fetch(pairs))
    assert [m.subject for m in fetched] == [f"{prefix}-bulk-{n}" for n in range(3)]
    for m in fetched:
        m.categories = ["Blue category"]
    updated = account.bulk_update([(m, ["categories"]) for m in fetched])
    assert all(isinstance(u, tuple) and u[1] for u in updated), updated
    moved = account.bulk_move(fetched[:2], fixture)
    assert all(isinstance(m, tuple) for m in moved), moved
    copied = account.bulk_copy([moved[0]], account.drafts)
    assert isinstance(copied[0], tuple), copied
    assert [m.categories for m in account.fetch([moved[0]])] == [["Blue category"]]
    assert fixture.filter(subject__startswith=f"{prefix}-bulk").delete() == [True, True]
    rest = account.drafts.filter(subject__startswith=f"{prefix}-bulk")
    assert sorted(r is True for r in account.bulk_delete(list(rest))) == [True, True]

    events = account.bulk_create(account.calendar, [
        CalendarItem(subject=f"{prefix}-bulk-ev{n}", start=start, end=start + dt.timedelta(minutes=30))
        for n in range(2)])
    contacts = account.bulk_create(account.contacts, [Contact(display_name=f"{prefix}-bulk-c{n}")
                                                      for n in range(2)])
    try:
        assert all(isinstance(e, CalendarItem) and e.id for e in events), events
        assert all(isinstance(c, Contact) and c.id for c in contacts), contacts
        both = [(e.id, e.changekey) for e in events] + [(c.id, c.changekey) for c in contacts]
        assert [type(i).__name__ for i in account.fetch(both)] == ["CalendarItem"] * 2 + ["Contact"] * 2
        assert account.bulk_delete(both) == [True] * 4
    finally:
        for item in [*events, *contacts]:
            if getattr(item, "id", None) and not isinstance(item, BaseException):
                try:
                    item.delete()
                except errors.ErrorItemNotFound:
                    pass
    assert account.calendar.filter(subject__startswith=f"{prefix}-bulk").count() == 0
    assert account.contacts.filter(display_name__startswith=f"{prefix}-bulk").count() == 0
    obs["bulk"] = {"messages": True, "events": True, "contacts": True, "pairs_by_kind": True}


def test_free_busy(run):
    """get_free_busy_info() sees an out-of-office event in the zone asked for (Graph's getSchedule may
    lag a few seconds behind a new event), and an address without a mailbox stands as an error."""
    from zoneinfo import ZoneInfo

    account, _, prefix, obs = run
    berlin = ZoneInfo("Europe/Berlin")
    start = EWSDateTime(2026, 12, 23, 10, tzinfo=berlin)
    event = CalendarItem(account=account, subject=f"{prefix}-freebusy", start=start,
                         end=start + dt.timedelta(minutes=30), legacy_free_busy_status="OOF")
    event.save()
    nobody = "ewsgraph-live-nobody@" + account.primary_smtp_address.split("@")[1]
    try:
        def views():
            found = list(account.protocol.get_free_busy_info(
                [(account, "Required", False), (nobody, "Required", False)],
                EWSDateTime(2026, 12, 23, 8, tzinfo=berlin), EWSDateTime(2026, 12, 23, 12, tzinfo=berlin),
                30))
            mine = found[0]
            events = mine.calendar_events or []
            ours = [e for e in events if (e.details.subject or "") == f"{prefix}-freebusy"]
            return (mine, ours, found[1]) if ours else None

        mine, (ours,), missing = poll(views, timeout=60)
        assert (ours.start, ours.end, ours.busy_type) == (start, start + dt.timedelta(minutes=30), "OOF")
        assert ours.start.tzinfo is berlin
        assert mine.merged[4] == "3"  # 10:00 is the fifth half hour from 08:00: OOF
        assert isinstance(missing, errors.ErrorMailRecipientNotFound)
        obs["free_busy"] = {"event": True, "merged": True, "missing": True}
    finally:
        event.delete()


def test_oof_settings_read(run):
    """account.oof_settings reads the mailbox's automatic replies (no change)."""
    from ewsgraph import OofSettings

    account, _, _, obs = run
    oof = account.oof_settings
    assert type(oof) is OofSettings and oof.state in OofSettings.STATE_CHOICES
    assert oof.external_audience in OofSettings.EXTERNAL_AUDIENCE_CHOICES
    obs["oof_read"] = {"state": oof.state}


@pytest.mark.skipif(os.environ.get("EWSGRAPH_LIVE_OOF_WRITE") != "1",
                    reason="changes the mailbox's automatic replies for a moment: "
                    "set EWSGRAPH_LIVE_OOF_WRITE=1")
def test_oof_settings_write_and_restore(run):
    """Scheduled automatic replies a year ahead (nobody gets one now), read back, then the mailbox's own
    settings put back as they were."""
    from ewsgraph import OofSettings

    account, _, prefix, obs = run
    before = account.oof_settings
    year = dt.datetime.now(dt.timezone.utc).year + 1
    planned = OofSettings(state=OofSettings.SCHEDULED, external_audience="Known",
                          start=EWSDateTime(year, 1, 5, 8, tzinfo=UTC),
                          end=EWSDateTime(year, 1, 9, 17, tzinfo=UTC),
                          internal_reply=f"{prefix} internal", external_reply=f"{prefix} external")
    try:
        account.oof_settings = planned
        after = account.oof_settings
        assert (after.state, after.external_audience, after.start, after.end) == (
            "Scheduled", "Known", planned.start, planned.end)
        assert f"{prefix} internal" in after.internal_reply and f"{prefix} external" in after.external_reply
    finally:
        restore = OofSettings(state=before.state, external_audience=before.external_audience,
                              internal_reply=before.internal_reply, external_reply=before.external_reply,
                              start=before.start, end=before.end)  # the window too, whatever the state
        account.oof_settings = restore
    assert account.oof_settings == before
    obs["oof_write"] = {"scheduled": True, "restored": True}


def test_contact_roundtrip(run):
    """A contact with every kind of entry saved, found, read back, changed, refreshed and deleted; a
    contact folder with a contact of its own. Not move_to_trash(): Graph cannot reach a contact in
    Deleted Items to clean it up (DELETE was checked once by hand, 14.11.2026)."""
    from ewsgraph import Contact
    from ewsgraph.folders import Contacts
    from ewsgraph.indexed_properties import EmailAddress, ImAddress, PhoneNumber, PhysicalAddress

    account, _, prefix, obs = run
    ada = Contact(
        folder=account.contacts, display_name=f"{prefix} Ada", given_name="Ada", surname=f"{prefix}-Lovelace",
        company_name="Analytical Engines", birthday=EWSDate(1815, 12, 10), children=["Byron"],
        body=Body("Notes"),
        email_addresses=[EmailAddress(email="ada@example.com"),
                         EmailAddress(label="EmailAddress2", email="ada2@example.com")],
        phone_numbers=[PhoneNumber(label="BusinessPhone", phone_number="+1 111"),
                       PhoneNumber(label="MobilePhone", phone_number="+1 333")],
        physical_addresses=[PhysicalAddress(label="Home", city="London", zipcode="N1")],
        im_addresses=[ImAddress(im_address="sip:ada@example.com")],
    )
    folder = None
    made = []
    try:
        ada.save()
        made.append(ada)
        (read,) = account.contacts.filter(surname=f"{prefix}-Lovelace")
        assert (read.display_name, read.company_name, read.birthday) == (
            f"{prefix} Ada", "Analytical Engines", EWSDate(1815, 12, 10))
        assert [e.email for e in read.email_addresses] == ["ada@example.com", "ada2@example.com"]
        assert [(p.label, p.phone_number) for p in read.phone_numbers] == [
            ("BusinessPhone", "+1 111"), ("MobilePhone", "+1 333")]
        assert read.physical_addresses == [PhysicalAddress(label="Home", city="London", zipcode="N1")]
        assert (read.body, read.children, read.changekey) == ("Notes", ["Byron"], ada.changekey)
        ordered = account.contacts.filter(surname__startswith=prefix).order_by("display_name")
        assert [c.display_name for c in ordered] == [f"{prefix} Ada"]

        read.job_title = "Programmer"
        read.phone_numbers = [PhoneNumber(label="HomePhone", phone_number="+1 222")]
        read.save()
        assert ada.refresh().job_title == "Programmer"
        assert [(p.label, p.phone_number) for p in ada.phone_numbers] == [("HomePhone", "+1 222")]

        folder = Contacts(parent=account.contacts, name=f"{prefix}-clients").save()
        assert (account.contacts / f"{prefix}-clients").id == folder.id
        bob = Contact(folder=folder, display_name=f"{prefix} Bob", surname=f"{prefix}-Builder").save()
        made.append(bob)
        assert [c.display_name for c in folder.all()] == [f"{prefix} Bob"]
        assert account.contacts.filter(surname__startswith=prefix).count() == 1  # the default folder only

        ada.delete()
        assert ada.id is None and account.contacts.filter(surname__startswith=prefix).count() == 0
        obs["contacts"] = {"roundtrip": True, "update": True, "folder": True, "delete": True}
    finally:
        for contact in made:
            if contact.id:
                contact.delete()
        if folder is not None and folder.id:
            folder.delete()


def test_event_attachment_roundtrip(run):
    """An event without attendees (Graph mails nobody) saved with a small file, a file large enough
    for an upload session and an attached message; read back in exchangelib's order (items first);
    then attach() and detach() on the saved event, and the listing after refresh()."""
    account, _, prefix, obs = run
    start = EWSDateTime(2026, 12, 8, 14, tzinfo=UTC)
    big = (bytes(range(256)) * 13_700)[:3_500_000]
    event = CalendarItem(
        account=account, subject=f"{prefix}-evatt", start=start, end=start + dt.timedelta(minutes=30),
        attachments=[FileAttachment(name="agenda.txt", content=b"agenda"),
                     FileAttachment(name="big.bin", content=big),
                     ItemAttachment(name="brief",
                                    item=Message(subject=f"{prefix}-brief", body="brief body"))],
    )
    try:
        event.save()
        assert all(att.attachment_id for att in event.attachments)
        (read,) = list(account.calendar.filter(subject=f"{prefix}-evatt"))
        assert read.has_attachments is True
        assert [(type(a).__name__, a.name) for a in read.attachments] == [
            ("ItemAttachment", "brief"), ("FileAttachment", "agenda.txt"), ("FileAttachment", "big.bin")]
        brief, agenda, stored_big = read.attachments
        assert brief.item.subject == f"{prefix}-brief" and brief.item.body == "brief body"
        assert agenda.content == b"agenda" and stored_big.content == big

        read.attach(FileAttachment(name="added.txt", content=b"added"))
        read.detach(agenda)
        read.refresh()
        assert [a.name for a in read.attachments] == ["brief", "big.bin", "added.txt"]
        obs["event_attachments"] = {"save": True, "upload_session": True, "item": True, "attach_detach": True}
    finally:
        if event.id:
            event.delete()
    assert account.calendar.filter(subject__startswith=prefix).count() == 0


def test_folder_tree_roundtrip(run):
    """Inside the run's folder: create a small tree, walk / glob / draw it, rename, move, delete."""
    account, folder, prefix, obs = run
    a = Folder(parent=folder, name="A").save()
    b = Folder(parent=a, name="B").save()
    c = Folder(parent=folder, name=prefix + "-c").save()
    with pytest.raises(errors.ErrorFolderExists):
        Folder(parent=folder, name="A").save()
    top = f"/root/{account.root.name}/{prefix}"
    walked = poll(lambda: [f for f in account.root.walk() if f.absolute.startswith(top + "/")])
    paths = [f.absolute for f in walked]
    assert sorted(paths) == [f"{top}/A", f"{top}/A/B", f"{top}/{prefix}-c"]
    assert paths.index(f"{top}/A") < paths.index(f"{top}/A/B")  # a folder before its subfolders
    assert [f.id for f in folder.walk()] == [f.id for f in walked]
    assert [f.id for f in account.root.glob(f"{prefix}/a/*")] == [b.id]  # case-insensitive
    assert [f.id for f in folder.glob("**/b")] == [b.id]
    assert folder.tree() == f"{prefix}\n├── A\n│   └── B\n└── {prefix}-c"
    assert (folder / "A" / "B").id == b.id
    b.name = "B renamed"
    b.save()
    assert (a / "B renamed").id == b.id and b.refresh().name == "B renamed"
    c.move(a)
    assert sorted(f.name for f in a.children) == ["B renamed", prefix + "-c"]
    assert Folder(account, c.id).parent_folder_id == a.id
    c.delete(delete_type=MOVE_TO_DELETED_ITEMS)
    trashed = poll(lambda: [f for f in account.trash.children if f.name == prefix + "-c"])[0]
    trashed.delete()  # HARD_DELETE
    b.delete(delete_type=SOFT_DELETE)
    assert [f.name for f in a.children] == []
    a.delete()
    assert folder.walk().folders == ()
    assert not [f for f in account.trash.children if f.name == prefix + "-c"]
    obs["folder_tree"] = {"walked": len(paths), "deleted": ["move_to_trash", "hard", "soft", "hard"]}


def _self_invitation(account, prefix, name, day):
    """A real meeting request in the mailbox: an iCalendar METHOD:REQUEST sent to itself, organizer a
    non-existent address in the tenant's domain. Answered with SAVE_ONLY below, so nothing is sent
    back."""
    import base64

    me = account.primary_smtp_address
    nobody = "ewsgraph-probe-nobody@" + me.split("@")[1]
    ics = "\r\n".join([
        "BEGIN:VCALENDAR", "PRODID:-//ewsgraph live test//EN", "VERSION:2.0", "METHOD:REQUEST",
        "BEGIN:VEVENT", f"UID:{prefix}-{name}", "SEQUENCE:0", "DTSTAMP:20261111T000000Z",
        f"DTSTART:202612{day}T100000Z", f"DTEND:202612{day}T103000Z", f"SUMMARY:{prefix}-{name}",
        f"ORGANIZER;CN=Nobody:mailto:{nobody}", f"ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:{me}",
        "END:VEVENT", "END:VCALENDAR", ""])
    mime = "\r\n".join([f"From: {me}", f"To: {me}", f"Subject: {prefix}-{name}", "MIME-Version: 1.0",
                         'Content-Type: text/calendar; charset="utf-8"; method=REQUEST', "", ics])
    account.transport.send(GraphRequest(
        "POST", f"{account.mailbox_path}/sendMail", content=base64.b64encode(mime.encode()),
        headers={"Content-Type": "text/plain"}, mailbox=me))


def test_meeting_request_responses(run):
    """Meeting requests come back as MeetingRequest; answering one through the request moves it to
    Deleted Items, as in EWS; answering through the calendar item does not. SAVE_ONLY: no answer is
    mailed to the (non-existent) organizer."""
    account, _, prefix, obs = run
    _self_invitation(account, prefix, "accept", "16")
    _self_invitation(account, prefix, "tentative", "17")
    try:
        names = (prefix + "-accept", prefix + "-tentative")  # the run's other tests share the prefix
        requests = [poll(lambda name=name: found(account.inbox, name))[0] for name in names]
        assert {type(r) for r in requests} == {MeetingRequest}
        assert not any(isinstance(r, Message) for r in requests)
        by_name = {r.subject: r for r in requests}
        assert by_name[prefix + "-accept"].accept(message_disposition=SAVE_ONLY) is True
        assert found(account.trash, prefix + "-accept")
        # not decline(): Exchange moves a declined event to Deleted Items, where Graph lists no events,
        # so the test could not clean it up
        event = account.calendar.get(subject=prefix + "-tentative")
        assert event.my_response_type == "NoResponseReceived"
        assert event.tentatively_accept(message_disposition=SAVE_ONLY) is True
        assert found(account.inbox, prefix + "-tentative")
        assert account.calendar.get(subject=prefix + "-tentative").my_response_type == "Tentative"
        assert account.calendar.get(subject=prefix + "-accept").my_response_type == "Accept"
        obs["meeting_responses"] = {"accepted": True, "tentative": True}
    finally:
        for item in account.calendar.filter(subject__startswith=prefix):
            item.delete()


def test_doctor(run, live_config):
    args = [sys.executable, "-m", "ewsgraph.cli", "doctor", "--tenant-id", live_config.tenant_id,
            "--client-id", live_config.client_id, "--mailbox", live_config.mailbox]
    env = os.environ.copy()
    if live_config.client_secret:
        env["EWSGRAPH_CLIENT_SECRET"] = live_config.client_secret
    else:
        args += ["--certificate", live_config.certificate_path]
        if live_config.certificate_thumbprint:
            args += ["--thumbprint", live_config.certificate_thumbprint]
    result = subprocess.run(args, env=env, capture_output=True, text=True, timeout=120, check=False)
    run[3]["doctor_exit_code"] = result.returncode
    assert result.returncode in (0, 3)


def test_inbox_rule_roundtrip(run):
    """An inbox rule created, read back, changed and deleted (Graph's messageRules). Its condition is the
    run's prefix in the subject, so no real mail matches it."""
    from ewsgraph.properties import Actions, Conditions, Exceptions, Rule, WithinSizeRange

    account, folder, prefix, obs = run
    rule = Rule(
        account=account, display_name=f"{prefix}-rule", priority=1, is_enabled=True,
        conditions=Conditions(contains_subject_strings=[f"{prefix}-never"], importance="High",
                              within_size_range=WithinSizeRange(minimum_size=1, maximum_size=500)),
        exceptions=Exceptions(is_automatic_reply=True),
        actions=Actions(move_to_folder=folder, assign_categories=[prefix], stop_processing_rules=True),
    )
    try:
        rule.save()
        (read,) = [r for r in account.rules if r.display_name == f"{prefix}-rule"]
        assert read.id == rule.id and read.is_enabled is True
        assert read.conditions.contains_subject_strings == [f"{prefix}-never"]
        assert read.conditions.within_size_range == WithinSizeRange(minimum_size=1, maximum_size=500)
        assert read.exceptions.is_automatic_reply is True
        assert read.actions.move_to_folder.folder_id == folder.id
        read.exceptions = None
        read.is_enabled = False
        read.save()
        (changed,) = [r for r in account.rules if r.id == rule.id]
        assert (changed.exceptions, changed.is_enabled) == (None, False)
        changed.delete()
        assert rule.id not in [r.id for r in account.rules]
        obs["rules"] = {"roundtrip": True}
    finally:
        if rule.id in [r.id for r in account.rules]:
            account.delete_rule(rule)


def test_sync_items_and_hierarchy(run):
    """sync_items() in the run's folder tells create, update, delete and read_flag_change as EWS does
    (compared once by hand, 15.11.2026); sync_hierarchy() sees a new subfolder."""
    account, run_folder, prefix, obs = run
    folder = Folder(parent=run_folder, name=f"{prefix}-sync").save()  # other tests use the run folder
    first = Message(account=account, folder=folder, subject=f"{prefix} sync 1", body="x").save()
    second = Message(account=account, folder=folder, subject=f"{prefix} sync 2", body="x").save()
    third = Message(account=account, folder=folder, subject=f"{prefix} sync 3", body="x").save()
    changes = poll(lambda: list(folder.sync_items(only_fields=["subject"])) or None)
    assert sorted(kind for kind, _ in changes) == ["create", "create", "create"]
    list(folder.sync_hierarchy())
    first.is_read = False  # a saved draft is read
    first.save(update_fields=["is_read"])
    second.categories = [prefix]
    second.save(update_fields=["categories"])
    third.delete()
    fourth = Message(account=account, folder=folder, subject=f"{prefix} sync 4", body="x").save()
    sub = Folder(parent=folder, name=f"{prefix}-sub").save()
    seen = {}

    def round_():
        for kind, item in folder.sync_items(only_fields=["subject"]):
            key = item.id if kind == "delete" else item[0].id if kind == "read_flag_change" else item.id
            seen[key] = kind
        return seen if len(seen) >= 4 else None

    poll(round_)
    assert seen[first.id] == "read_flag_change" and seen[second.id] == "update"
    assert seen[fourth.id] == "create" and "delete" in seen.values()
    folders = poll(lambda: list(folder.sync_hierarchy()) or None)
    assert ("create", sub.id) in [(kind, f.id) for kind, f in folders]
    obs["sync"] = {"changes": sorted(seen.values())}


def test_resolve_names_and_expand_dl(run, live_config):
    """The test mailbox and the distribution lists setup.ps1 -CreateDistributionLists made."""
    account, _, _, obs = run
    domain = live_config.mailbox.split("@")[1]
    (me,) = account.protocol.resolve_names([live_config.mailbox])
    assert me.email_address.lower() == live_config.mailbox.lower() and me.mailbox_type == "Mailbox"
    (missing,) = account.protocol.resolve_names([f"zz-nobody-{uuid.uuid4().hex[:8]}"])
    assert isinstance(missing, errors.ErrorNameResolutionNoResults)
    lists = account.protocol.resolve_names([f"smtp:ewsgraph-dl@{domain}"])
    if not lists or isinstance(lists[0], Exception):
        pytest.skip("No ewsgraph-dl distribution list: run setup.ps1 -CreateDistributionLists")
    assert lists[0].mailbox_type == "PublicDL"
    members = account.protocol.expand_dl(f"ewsgraph-dl@{domain}")
    addresses = {m.email_address.lower(): m.mailbox_type for m in members}
    assert addresses[live_config.mailbox.lower()] == "Mailbox"
    assert addresses[f"ewsgraph-dl-nested@{domain}".lower()] == "PublicDL"
    obs["directory"] = {"members": len(members)}


def test_task_roundtrip(run):
    """A To Do task saved, found, read back, completed, changed and deleted (account.tasks)."""
    from decimal import Decimal

    from ewsgraph import Task

    account, _, prefix, obs = run
    task = Task(account=account, folder=account.tasks, subject=f"{prefix} task", body="first",
                due_date=EWSDate(2026, 12, 1), importance="High", categories=[prefix], status="InProgress")
    try:
        task.save()
        (read,) = account.tasks.filter(subject__startswith=prefix, is_complete=False)
        assert (read.id, read.body, read.importance) == (task.id, "first", "High")
        assert read.due_date == EWSDate(2026, 12, 1)
        assert (read.status, read.percent_complete, read.is_recurring) == ("InProgress", Decimal(0), False)
        with pytest.raises(errors.UnsupportedFeature):
            read.percent_complete = Decimal(40)
            read.save()
        read.percent_complete = Decimal(0)
        read.complete()
        done = account.tasks.get(id=task.id)
        assert (done.is_complete, done.percent_complete, done.status_description) == (True, Decimal(100),
                                                                                       "Completed")
        assert done.complete_date is not None
        done.subject, done.categories, done.body = f"{prefix} task renamed", None, None
        done.save()
        again = task.refresh()
        assert (again.subject, again.categories, again.body) == (f"{prefix} task renamed", None, None)
        assert account.tasks.filter(subject__startswith=prefix).count() == 1
        task.delete()
        assert account.tasks.filter(subject__startswith=prefix).count() == 0
        obs["tasks"] = {"roundtrip": True}
    finally:
        if task.id:
            task.delete()
