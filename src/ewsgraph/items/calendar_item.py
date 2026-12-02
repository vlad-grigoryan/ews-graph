"""exchangelib.items.calendar_item names: ``from ewsgraph.items.calendar_item import OCCURRENCE`` works."""

from __future__ import annotations

from ..constants import SEND_AND_SAVE_COPY, SEND_TO_NONE
from . import (
    CALENDAR_ITEM_CHOICES,
    EXCEPTION,
    OCCURRENCE,
    RECURRING_MASTER,
    SINGLE,
    AcceptItem,
    CalendarItem,
    CancelCalendarItem,
    DeclineItem,
    MeetingCancellation,
    MeetingMessage,
    MeetingRequest,
    MeetingResponse,
    TentativelyAcceptItem,
)

CONFERENCE_TYPES = ("NetMeeting", "NetShow", "Chat")

__all__ = [
    "AcceptItem",
    "CALENDAR_ITEM_CHOICES",
    "CONFERENCE_TYPES",
    "CalendarItem",
    "CancelCalendarItem",
    "DeclineItem",
    "EXCEPTION",
    "MeetingCancellation",
    "MeetingMessage",
    "MeetingRequest",
    "MeetingResponse",
    "OCCURRENCE",
    "RECURRING_MASTER",
    "SEND_AND_SAVE_COPY",
    "SEND_TO_NONE",
    "SINGLE",
    "TentativelyAcceptItem",
]
