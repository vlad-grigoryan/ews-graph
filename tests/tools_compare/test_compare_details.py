"""Content fields of the comparison: body, attachments, importance, categories, recipients. Offline.

Written after the first run on a real tenant (11.11.2026): Exchange builds the HTML of replies and
forwards differently for EWS and for Graph, while the text a reader sees is the same.
"""

import hashlib

import pytest
from compare_fakes import ELMailbox, FakeMessage
from tools.compare_ews.diffing import FIELD, Difference
from tools.compare_ews.normalize import UNSUPPORTED, normalise_field, normalise_items, visible_text
from tools.compare_ews.scenarios import DEFAULT_SCENARIO, DETAIL_FIELDS

from ewsgraph import Body, HTMLBody, Mailbox

EWS_HTML = (
    '<html><head>\r\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">'
    '<meta name="Generator" content="Microsoft Exchange Server"><!-- converted from text -->'
    "<style><!-- .EmailQuote { margin-left: 1pt; } --></style></head>"
    "<body><font size=\"2\"><span style=\"font-size:11pt;\"><div>This is the reply.</div></span></font>"
    "</body></html>"
)
GRAPH_HTML = (
    '<html><head>\r\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">'
    '<meta name="Generator" content="Microsoft Exchange Server"><style>\r\n<!--\r\n.EmailQuote\r\n'
    "\t{margin-left:1pt;}\r\n-->\r\n</style></head>\r\n<body>\r\n<font size=\"2\">"
    "<span style=\"font-size:11pt;\">\r\n<div>This is the reply.</div>\r\n</span></font>\r\n"
    "</body>\r\n</html>"
)


class FileAttachment:
    """Look-alike of either library's FileAttachment (the comparison goes by the class name)."""

    def __init__(self, name, content, content_type="text/plain", is_inline=False):
        self.name, self.content, self.content_type, self.is_inline = name, content, content_type, is_inline
        self.size = len(content) + 150


class ItemAttachment:
    def __init__(self, name, item=None):
        self.name, self.content_type, self.size, self.is_inline = name, None, 900, False
        self.item = item


class CalendarItem:
    def __init__(self, **fields):
        self.__dict__.update(fields)


class HTMLLookalike(str):
    """exchangelib's HTMLBody: another class, the same name."""


HTMLLookalike.__name__ = "HTMLBody"


def body(value):
    return normalise_field(FakeMessage(body=value), "body")


def test_html_bodies_are_compared_by_the_text_a_reader_sees():
    assert visible_text(EWS_HTML) == visible_text(GRAPH_HTML) == "This is the reply."
    assert body(HTMLLookalike(EWS_HTML)) == body(HTMLBody(GRAPH_HTML)) == "html: This is the reply."


def test_visible_text_decodes_entities_and_drops_hidden_parts():
    markup = "<p>Q4 &ndash; plan&nbsp;&amp; budget</p><script>x()</script><!-- c --><p>&lt;draft&gt;</p>"
    assert visible_text(markup) == "Q4 – plan & budget <draft>"


def test_text_bodies_are_compared_as_they_are():
    assert body(Body("Line 1\nLine 2")) == "text: Line 1\nLine 2"
    assert body(Body("Line 1\nLine 2")) != body(Body("Line 1\r\nLine 2"))


def test_the_body_type_counts():
    assert body(Body("hello")) != body(HTMLBody("<p>hello</p>"))


def test_an_empty_body_none_is_not_an_empty_string():
    # exchangelib reads an empty plain-text body as None
    assert body(None) is None
    assert body(Body("")) == "text: "


def test_unsupported_body_stays_unsupported():
    class Refuses:
        @property
        def body(self):
            from ewsgraph.errors import UnsupportedField

            raise UnsupportedField("Message", "body", reason="test")

    assert normalise_field(Refuses(), "body") == UNSUPPORTED


def attachments(*values):
    return normalise_field(FakeMessage(attachments=list(values)), "attachments")


def test_attachments_are_compared_by_metadata_and_content_hash():
    left = attachments(FileAttachment("report.csv", b"name,value\nalpha,1\n", "text/csv"))
    right = attachments(FileAttachment("report.csv", b"name,value\nalpha,1\n", "text/csv"))
    digest = hashlib.sha256(b"name,value\nalpha,1\n").hexdigest()[:16]
    assert left == right == [
        f"FileAttachment name='report.csv' content_type='text/csv' size=169 is_inline=False sha256={digest}"
    ]


def test_different_attachment_content_is_a_difference():
    assert attachments(FileAttachment("a.txt", b"one")) != attachments(FileAttachment("a.txt", b"two"))


def test_item_attachments_have_no_content_hash():
    assert attachments(ItemAttachment("fwd.eml")) == [
        "ItemAttachment name='fwd.eml' content_type=None size=900 is_inline=False item=None"
    ]


def test_the_attached_item_is_compared_with_its_own_attachments():
    def side(mailbox, html):
        inner = FakeMessage(subject="inner", author=mailbox("Some@Example.com"), to_recipients=[],
                            cc_recipients=None, datetime_sent=None, is_draft=False, is_read=True,
                            message_id="<i@x>", body=html("<p>inner <b>x</b></p>"),
                            attachments=[FileAttachment("deep.txt", b"deep"), ItemAttachment("level2")])
        return attachments(ItemAttachment("fwd.eml", inner))

    def ews_mailbox(address):
        return ELMailbox(address)

    def graph_mailbox(address):
        return Mailbox(email_address=address)

    left, right = side(ews_mailbox, HTMLLookalike), side(graph_mailbox, HTMLBody)
    assert left == right
    (value,) = left
    assert "item=FakeMessage(subject='inner', author='some@example.com'" in value
    assert "body='html: inner x'" in value
    digest = hashlib.sha256(b"deep").hexdigest()[:16]
    deep = ("FileAttachment name='deep.txt' content_type='text/plain' size=154 is_inline=False "
            f"sha256={digest}")
    assert deep in value
    assert value.endswith("ItemAttachment name='level2' content_type=None size=900 is_inline=False\"])")


def test_an_attached_event_is_compared_by_its_times():
    import datetime as dt

    start = dt.datetime(2026, 12, 1, 10, tzinfo=dt.timezone.utc)
    event = CalendarItem(subject="ev", start=start, end=start + dt.timedelta(hours=1), is_all_day=False,
                         body=None)
    assert attachments(ItemAttachment("ev", event)) == [
        "ItemAttachment name='ev' content_type=None size=900 is_inline=False item=CalendarItem("
        "subject='ev', start='2026-12-01T10:00:00Z', end='2026-12-01T11:00:00Z', is_all_day=False, "
        "body=None, attachments=[])"
    ]


def test_an_attached_event_without_attachment_support_says_so():
    # ewsgraph's CalendarItem refuses `attachments` in v0.1; the string must not be read as a list
    class Event:
        subject, start, end, is_all_day, body = "ev", None, None, False, None

        @property
        def attachments(self):
            from ewsgraph.errors import UnsupportedField

            raise UnsupportedField("CalendarItem", "attachments", reason="test")

    Event.__name__ = "CalendarItem"
    (value,) = attachments(ItemAttachment("ev", Event()))
    assert value.endswith("item=CalendarItem(subject='ev', start=None, end=None, is_all_day=False, "
                          "body=None, attachments='<unsupported field>')")


def test_attachments_an_attached_item_cannot_list_show_the_error():
    class Request:
        subject = "r"

        @property
        def attachments(self):
            from ewsgraph.errors import UnsupportedFeature

            raise UnsupportedFeature("Graph did not send the attachments")

    Request.__name__ = "MeetingRequest"
    (value,) = attachments(ItemAttachment("req", Request()))
    assert value.endswith("attachments='<UnsupportedFeature>')")


def test_an_item_that_cannot_be_read_shows_the_error():
    class Refuses:
        name, content_type, size, is_inline = "c", None, 1, False

        @property
        def item(self):
            from ewsgraph.errors import UnsupportedFeature

            raise UnsupportedFeature("contact")

    Refuses.__name__ = "ItemAttachment"
    assert attachments(Refuses())[0].endswith("item=<UnsupportedFeature>")


def test_no_attachments_list_and_none_differ():
    assert attachments() == []
    assert normalise_field(FakeMessage(attachments=None), "attachments") is None


def test_importance_categories_and_recipients():
    el = FakeMessage(message_id="<m1@x>", importance="High", categories=None,
                     to_recipients=[ELMailbox("Me@Contoso.com")], cc_recipients=[ELMailbox("CC@Contoso.com")])
    eg = FakeMessage(message_id="<m1@x>", importance="High", categories=[],
                     to_recipients=[Mailbox(email_address="me@contoso.com")],
                     cc_recipients=[Mailbox(email_address="cc@contoso.com")])
    left = normalise_items([el], DETAIL_FIELDS).records["<m1@x>"]
    right = normalise_items([eg], DETAIL_FIELDS).records["<m1@x>"]
    assert left["to_recipients"] == right["to_recipients"] == ["me@contoso.com"]
    assert left["cc_recipients"] == right["cc_recipients"] == ["cc@contoso.com"]
    assert left["importance"] == right["importance"] == "High"
    # no categories: exchangelib None, a list [] is a real difference for `if msg.categories is None`
    assert left["categories"] is None and right["categories"] == []


def test_the_details_step_is_in_the_default_scenario():
    step = {s.name: s for s in DEFAULT_SCENARIO}["inbox_details_latest_50"]
    assert set(DETAIL_FIELDS) <= set(step.fields)
    assert "datetime_received" in step.fields  # the sort field is always compared


def test_a_long_text_difference_is_shown_around_the_first_differing_character():
    a = "text: " + "x" * 500 + "A" + "y" * 500
    b = "text: " + "x" * 500 + "B" + "y" * 500
    text = Difference(FIELD, key="<m1@x>", field="body", exchangelib=a, ewsgraph=b).describe()
    assert "first difference at char 506" in text and "(1007 chars)" in text
    assert len(text) < 400


def test_a_short_difference_is_shown_whole():
    diff = Difference(FIELD, key="<m1@x>", field="importance", exchangelib="High", ewsgraph="Normal")
    text = diff.describe()
    assert text == "importance of <m1@x>: exchangelib 'High', ewsgraph 'Normal'"


def test_contact_entries_are_compared_by_their_attributes():
    exchangelib = pytest.importorskip("exchangelib")
    from exchangelib.indexed_properties import PhoneNumber as ELPhone

    from ewsgraph.indexed_properties import PhoneNumber

    left = normalise_field(FakeMessage(phone_numbers=[ELPhone(label="MobilePhone", phone_number="1")]),
                           "phone_numbers")
    right = normalise_field(FakeMessage(phone_numbers=[PhoneNumber(label="MobilePhone", phone_number="1")]),
                            "phone_numbers")
    assert left == right == [{"label": "MobilePhone", "phone_number": "1"}]
    assert exchangelib is not None


def test_only_folders_a_user_made_are_compared_under_contacts():
    from tools.compare_ews.normalize import is_contact_folder_class

    assert is_contact_folder_class("IPF.Contact") and is_contact_folder_class(None)
    assert not is_contact_folder_class("IPF.Contact.GalContacts")


def test_free_busy_views_compare_without_the_ids():
    import datetime as dt

    from tools.compare_ews.normalize import free_busy_record

    from ewsgraph.errors import ErrorMailRecipientNotFound
    from ewsgraph.properties import CalendarEvent, CalendarEventDetails, FreeBusyView

    start = dt.datetime(2026, 12, 5, 9, tzinfo=dt.timezone.utc)

    def view(event_id):
        details = CalendarEventDetails(id=event_id, subject="Planning", is_recurring=True)
        return FreeBusyView(view_type="DetailedMerged", merged="020",
                            calendar_events=[CalendarEvent(start=start, end=start, details=details)])

    assert free_busy_record(view("EWS-ID")) == free_busy_record(view(None))
    assert free_busy_record(view(None))["events"][0]["start"] == "2026-12-05T09:00:00Z"
    assert free_busy_record(ErrorMailRecipientNotFound("x")) == {"error": "ErrorMailRecipientNotFound"}
