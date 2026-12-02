"""exchangelib.recurrence on Microsoft Graph: the same classes, values and str() output.

A CalendarItem's ``recurrence`` is a ``Recurrence(pattern=..., boundary=...)``, as in exchangelib.
Enum values behave as in exchangelib: a pattern takes ``MONDAY`` or ``1``, and ``clean()`` (run on
save) stores the 1-based integer; patterns read from Graph hold integers.

Graph's event.recurrence (checked on a tenant 11.11.2026 against the same series made through EWS):
- pattern types daily, weekly, absoluteMonthly, relativeMonthly, absoluteYearly, relativeYearly map
  one to one to exchangelib's six pattern classes;
- EWS's weekday groups are lists in Graph: DAY is all seven days, WEEK_DAY Monday to Friday,
  WEEKEND_DAY Saturday and Sunday;
- the range is numbered, endDate or noEnd (NumberedPattern, EndDatePattern, NoEndPattern);
- when the item's start is not on the pattern, Exchange moves the series to the first matching
  day on or after the range start, through EWS and Graph alike;
- the series follows the wall clock of the start's time zone across daylight saving changes.
"""

from __future__ import annotations

import datetime as dt
import logging
from typing import Any, ClassVar

from .fields import (  # noqa: F401  (exchangelib.recurrence imports these from exchangelib.fields)
    DAY,
    EXTRA_WEEKDAY_OPTIONS,
    FIRST,
    FOURTH,
    LAST,
    MONDAY,
    MONTHS,
    SECOND,
    THIRD,
    WEEK_DAY,
    WEEK_NUMBERS,
    WEEKDAY_NAMES,
    WEEKDAYS,
    WEEKEND_DAY,
    EWSDate,
)

log = logging.getLogger(__name__)

_GRAPH_DAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
_GRAPH_INDEX = ("first", "second", "third", "fourth", "last")
# exchangelib weekday number (1-based in WEEKDAYS) -> Graph daysOfWeek
_WEEKDAY_GROUPS = {8: _GRAPH_DAYS, 9: _GRAPH_DAYS[:5], 10: _GRAPH_DAYS[5:]}


def _month_to_str(month):
    return MONTHS[month - 1] if isinstance(month, int) else month


def _weekday_to_str(weekday):
    return WEEKDAYS[weekday - 1] if isinstance(weekday, int) else weekday


def _week_number_to_str(week_number):
    return WEEK_NUMBERS[week_number - 1] if isinstance(week_number, int) else week_number


class _Field:
    """One attribute of an element: plain int, enum (1-based int or name), list of enum, or date."""

    def __init__(self, name, kind="int", enum=None, minimum=None, maximum=None, required=True, default=None):
        self.name, self.kind, self.enum = name, kind, enum
        self.minimum, self.maximum, self.required, self.default = minimum, maximum, required, default

    def clean(self, owner, value):
        where = f"{self.name!r} on {owner}"
        if value is None:
            value = self.default  # as in exchangelib, defaults apply on clean(), not on creation
        if value is None:
            if self.required:
                raise ValueError(f"Field {where} must not be None")
            return None
        if self.kind == "enum":
            return self._enum_value(where, value)
        if self.kind == "enum_list":
            if isinstance(value, (int, str)):
                value = [value]
            value = [self._enum_value(where, v) for v in value]
            if not value:
                raise ValueError(f"Value {value!r} on field {where} must not be empty")
            if len(value) > len(set(value)):
                raise ValueError(f"List entries {value!r} on field {where} must be unique")
            return value
        if self.kind == "date":
            if isinstance(value, dt.datetime):
                value = value.date()
            if not isinstance(value, dt.date):
                raise TypeError(f"Field {where} must be a date, not {value!r}")
            return EWSDate.from_date(value)
        if type(value) is not int:
            raise TypeError(f"Field {where} must be an integer, not {value!r}")
        if self.minimum is not None and value < self.minimum:
            raise ValueError(f"Value {value} on field {where} must be greater than {self.minimum}")
        if self.maximum is not None and value > self.maximum:
            raise ValueError(f"Value {value} on field {where} must be less than {self.maximum}")
        return value

    def _enum_value(self, where, value):
        if isinstance(value, str):
            if value not in self.enum:
                raise ValueError(f"Value {value!r} on field {where} must be one of {sorted(self.enum)}")
            return self.enum.index(value) + 1
        if type(value) is not int or not 1 <= value <= len(self.enum):
            raise ValueError(f"Value {value!r} on field {where} must be in range 1 -> {len(self.enum)}")
        return value

    def as_string(self, value):
        return self.enum[value - 1]


class _Element:
    """exchangelib's EWSElement, reduced to what recurrence values need: fields, clean(), eq, repr."""

    FIELDS: ClassVar[tuple[_Field, ...]] = ()

    def __init__(self, **kwargs: Any):
        names = {f.name for f in self.FIELDS}
        for key in kwargs:
            if key not in names:
                raise AttributeError(f"{key!r} is not a valid attribute. See {type(self).__name__}.FIELDS")
        for f in self.FIELDS:
            setattr(self, f.name, kwargs.get(f.name))

    def clean(self, version=None):
        for f in self.FIELDS:
            setattr(self, f.name, f.clean(type(self).__name__, getattr(self, f.name)))

    def _field_vals(self):
        vals = []
        for f in self.FIELDS:
            val = getattr(self, f.name)
            if f.kind == "enum" and isinstance(val, int):
                val = f.as_string(val)
            vals.append((f.name, val))
        return vals

    def __eq__(self, other):
        return type(self) is type(other) and hash(self) == hash(other)

    def __hash__(self):
        return hash(
            tuple(
                tuple(getattr(self, f.name) or ()) if f.kind == "enum_list" else getattr(self, f.name)
                for f in self.FIELDS
            )
        )

    def __repr__(self):
        args = ", ".join(f"{name}={val!r}" for name, val in self._field_vals())
        return f"{type(self).__name__}({args})"


class Pattern(_Element):
    """Base class for the recurrence patterns."""


class Regeneration(Pattern):
    """Base class for task regeneration patterns (exchangelib's; tasks are not in ewsgraph)."""


class AbsoluteYearlyPattern(Pattern):
    FIELDS = (
        _Field("day_of_month", minimum=1, maximum=31),
        _Field("month", "enum", MONTHS),
    )

    def __str__(self):
        return f"Occurs on day {self.day_of_month} of {_month_to_str(self.month)}"


class RelativeYearlyPattern(Pattern):
    FIELDS = (
        _Field("weekday", "enum", WEEKDAYS),
        _Field("week_number", "enum", WEEK_NUMBERS),
        _Field("month", "enum", MONTHS),
    )

    def __str__(self):
        return (
            f"Occurs on weekday {_weekday_to_str(self.weekday)} "
            f"in the {_week_number_to_str(self.week_number)} "
            f"week of {_month_to_str(self.month)}"
        )


class AbsoluteMonthlyPattern(Pattern):
    FIELDS = (
        _Field("interval", minimum=1, maximum=99),
        _Field("day_of_month", minimum=1, maximum=31),
    )

    def __str__(self):
        return f"Occurs on day {self.day_of_month} of every {self.interval} month(s)"


class RelativeMonthlyPattern(Pattern):
    FIELDS = (
        _Field("interval", minimum=1, maximum=99),
        _Field("weekday", "enum", WEEKDAYS),
        _Field("week_number", "enum", WEEK_NUMBERS),
    )

    def __str__(self):
        return (
            f"Occurs on weekday {_weekday_to_str(self.weekday)} "
            f"in the {_week_number_to_str(self.week_number)} "
            f"week of every {self.interval} month(s)"
        )


class WeeklyPattern(Pattern):
    FIELDS = (
        _Field("interval", minimum=1, maximum=99),
        _Field("weekdays", "enum_list", WEEKDAY_NAMES),
        _Field("first_day_of_week", "enum", WEEKDAY_NAMES, default=1),
    )

    def __str__(self):
        weekdays = [_weekday_to_str(i) for i in self.FIELDS[1].clean(type(self).__name__, self.weekdays)]
        return (
            f"Occurs on weekdays {', '.join(weekdays)} of every {self.interval} week(s) "
            "where the first day of "
            f"the week is {_weekday_to_str(self.first_day_of_week)}"
        )


class DailyPattern(Pattern):
    FIELDS = (_Field("interval", minimum=1, maximum=999),)

    def __str__(self):
        return f"Occurs every {self.interval} day(s)"


class YearlyRegeneration(Regeneration):
    FIELDS = (_Field("interval", minimum=1),)

    def __str__(self):
        return f"Regenerates every {self.interval} year(s)"


class MonthlyRegeneration(Regeneration):
    FIELDS = (_Field("interval", minimum=1),)

    def __str__(self):
        return f"Regenerates every {self.interval} month(s)"


class WeeklyRegeneration(Regeneration):
    FIELDS = (_Field("interval", minimum=1),)

    def __str__(self):
        return f"Regenerates every {self.interval} week(s)"


class DailyRegeneration(Regeneration):
    FIELDS = (_Field("interval", minimum=1),)

    def __str__(self):
        return f"Regenerates every {self.interval} day(s)"


class Boundary(_Element):
    """Base class for the recurrence ranges."""


class NoEndPattern(Boundary):
    FIELDS = (_Field("start", "date"),)

    def __str__(self):
        return f"Starts on {self.start}"


class EndDatePattern(Boundary):
    FIELDS = (_Field("start", "date"), _Field("end", "date"))

    def __str__(self):
        return f"Starts on {self.start}, ends on {self.end}"


class NumberedPattern(Boundary):
    FIELDS = (_Field("start", "date"), _Field("number", minimum=1, maximum=999))

    def __str__(self):
        return f"Starts on {self.start} and occurs {self.number} time(s)"


class Occurrence:
    """One occurrence of a series, as in a master's first_occurrence, last_occurrence and
    modified_occurrences: the Graph id of the occurrence, its start and end, and its original start."""

    def __init__(self, id=None, changekey=None, start=None, end=None, original_start=None):  # noqa: A002
        self.id, self.changekey = id, changekey
        self.start, self.end, self.original_start = start, end, original_start

    @property
    def _id(self):
        from .properties import ItemId

        return ItemId(id=self.id, changekey=self.changekey) if self.id else None

    def __eq__(self, other):
        return type(self) is type(other) and self._key() == other._key()

    def __hash__(self):
        return hash(self._key())

    def _key(self):
        return (self.id, self.changekey, self.start, self.end, self.original_start)

    def __repr__(self):
        return (
            f"{type(self).__name__}(_id={self._id!r}, start={self.start!r}, end={self.end!r}, "
            f"original_start={self.original_start!r})"
        )


class FirstOccurrence(Occurrence):
    pass


class LastOccurrence(Occurrence):
    pass


class DeletedOccurrence:
    """A deleted occurrence of a series: its original start."""

    def __init__(self, start=None):
        self.start = start

    def __eq__(self, other):
        return type(self) is type(other) and self.start == other.start

    def __hash__(self):
        return hash(self.start)

    def __repr__(self):
        return f"DeletedOccurrence(start={self.start!r})"


PATTERN_CLASSES = (
    AbsoluteYearlyPattern,
    RelativeYearlyPattern,
    AbsoluteMonthlyPattern,
    RelativeMonthlyPattern,
    WeeklyPattern,
    DailyPattern,
)
REGENERATION_CLASSES = YearlyRegeneration, MonthlyRegeneration, WeeklyRegeneration, DailyRegeneration
BOUNDARY_CLASSES = NoEndPattern, EndDatePattern, NumberedPattern


class Recurrence(_Element):
    """``Recurrence(pattern=WeeklyPattern(...), boundary=NumberedPattern(...))``, or the shortcut
    ``Recurrence(pattern=..., start=date, end=date | number=n)`` as in exchangelib."""

    FIELDS = (_Field("pattern", "element"), _Field("boundary", "element"))

    def __init__(self, **kwargs: Any):
        start = kwargs.pop("start", None)
        end = kwargs.pop("end", None)
        number = kwargs.pop("number", None)
        if any([start, end, number]):
            if "boundary" in kwargs:
                raise ValueError("'boundary' is not allowed in combination with 'start', 'end' or 'number'")
            if start and not end and not number:
                kwargs["boundary"] = NoEndPattern(start=start)
            elif start and end and not number:
                kwargs["boundary"] = EndDatePattern(start=start, end=end)
            elif start and number and not end:
                kwargs["boundary"] = NumberedPattern(start=start, number=number)
            else:
                raise ValueError("Unsupported 'start', 'end', 'number' combination")
        super().__init__(**kwargs)

    def clean(self, version=None):
        if not isinstance(self.pattern, Pattern):
            raise ValueError(f"'pattern' on Recurrence must be a Pattern, not {self.pattern!r}")
        if isinstance(self.pattern, Regeneration):
            raise ValueError(
                f"{type(self.pattern).__name__} is for task recurrences (exchangelib's TaskRecurrence), "
                "not for calendar items"
            )
        if not isinstance(self.boundary, Boundary):
            raise ValueError(f"'boundary' on Recurrence must be a Boundary, not {self.boundary!r}")
        self.pattern.clean(version)
        self.boundary.clean(version)

    def __str__(self):
        return f"Pattern: {self.pattern}, Boundary: {self.boundary}"


class TaskRecurrence(Recurrence):
    """exchangelib's task recurrence. Tasks are not in ewsgraph; the class exists for imports."""


# --- Graph -----------------------------------------------------------------------------------------


def to_graph(recurrence: Recurrence) -> dict[str, Any]:
    """Graph's patternedRecurrence for a Recurrence (validated with clean() first, as on save)."""
    if not isinstance(recurrence, Recurrence):
        raise ValueError(f"'recurrence' must be a Recurrence, not {recurrence!r}")
    recurrence.clean()
    p, b = recurrence.pattern, recurrence.boundary
    if isinstance(p, DailyPattern):
        pattern = {"type": "daily", "interval": p.interval}
    elif isinstance(p, WeeklyPattern):
        pattern = {
            "type": "weekly",
            "interval": p.interval,
            "daysOfWeek": [_GRAPH_DAYS[d - 1] for d in sorted(p.weekdays)],
            "firstDayOfWeek": _GRAPH_DAYS[p.first_day_of_week - 1],
        }
    elif isinstance(p, AbsoluteMonthlyPattern):
        pattern = {"type": "absoluteMonthly", "interval": p.interval, "dayOfMonth": p.day_of_month}
    elif isinstance(p, RelativeMonthlyPattern):
        pattern = {
            "type": "relativeMonthly",
            "interval": p.interval,
            "daysOfWeek": _days_for_weekday(p.weekday),
            "index": _GRAPH_INDEX[p.week_number - 1],
        }
    elif isinstance(p, AbsoluteYearlyPattern):
        pattern = {"type": "absoluteYearly", "interval": 1, "month": p.month, "dayOfMonth": p.day_of_month}
    else:  # RelativeYearlyPattern
        pattern = {
            "type": "relativeYearly",
            "interval": 1,
            "month": p.month,
            "daysOfWeek": _days_for_weekday(p.weekday),
            "index": _GRAPH_INDEX[p.week_number - 1],
        }
    rng: dict[str, Any] = {"startDate": b.start.isoformat()}
    if isinstance(b, NoEndPattern):
        rng["type"] = "noEnd"
    elif isinstance(b, EndDatePattern):
        rng.update(type="endDate", endDate=b.end.isoformat())
    else:
        rng.update(type="numbered", numberOfOccurrences=b.number)
    return {"pattern": pattern, "range": rng}


def from_graph(data: Any) -> Recurrence | None:
    """A Recurrence from Graph's patternedRecurrence (None stays None). Values are integers, as
    exchangelib returns them from EWS."""
    if not data:
        return None
    p, r = data.get("pattern") or {}, data.get("range") or {}
    kind = p.get("type")
    interval = p.get("interval") or 1
    if kind == "daily":
        pattern: Pattern = DailyPattern(interval=interval)
    elif kind == "weekly":
        pattern = WeeklyPattern(
            interval=interval,
            weekdays=sorted(_day_number(d) for d in p.get("daysOfWeek") or ()),
            first_day_of_week=_day_number(p.get("firstDayOfWeek") or "sunday"),
        )
    elif kind == "absoluteMonthly":
        pattern = AbsoluteMonthlyPattern(interval=interval, day_of_month=p.get("dayOfMonth"))
    elif kind == "relativeMonthly":
        pattern = RelativeMonthlyPattern(
            interval=interval, weekday=_weekday_for_days(p.get("daysOfWeek")), week_number=_index(p)
        )
    elif kind == "absoluteYearly":
        _check_yearly_interval(interval)
        pattern = AbsoluteYearlyPattern(day_of_month=p.get("dayOfMonth"), month=p.get("month"))
    elif kind == "relativeYearly":
        _check_yearly_interval(interval)
        pattern = RelativeYearlyPattern(
            weekday=_weekday_for_days(p.get("daysOfWeek")), week_number=_index(p), month=p.get("month")
        )
    else:
        raise ValueError(f"Unknown Graph recurrence pattern type {kind!r}")
    start = EWSDate.from_string(r["startDate"])
    if r.get("type") == "noEnd":
        boundary: Boundary = NoEndPattern(start=start)
    elif r.get("type") == "endDate":
        boundary = EndDatePattern(start=start, end=EWSDate.from_string(r["endDate"]))
    else:
        boundary = NumberedPattern(start=start, number=r.get("numberOfOccurrences"))
    return Recurrence(pattern=pattern, boundary=boundary)


def _days_for_weekday(weekday: int) -> list[str]:
    if weekday in _WEEKDAY_GROUPS:
        return list(_WEEKDAY_GROUPS[weekday])
    return [_GRAPH_DAYS[weekday - 1]]


def _day_number(name: str) -> int:
    return _GRAPH_DAYS.index(name.lower()) + 1


def _weekday_for_days(days: Any) -> int:
    days = tuple(sorted({d.lower() for d in days or ()}, key=_GRAPH_DAYS.index))
    if len(days) == 1:
        return _day_number(days[0])
    for number, group in _WEEKDAY_GROUPS.items():
        if days == group:
            return number
    # Graph allows any set of days here; EWS (and exchangelib) only one day or one of the groups.
    log.warning("Graph recurrence days %s have no exchangelib equivalent; using %s", days, days[0])
    return _day_number(days[0]) if days else 1


def _index(pattern: dict[str, Any]) -> int:
    return _GRAPH_INDEX.index((pattern.get("index") or "first").lower()) + 1


def _check_yearly_interval(interval: int) -> None:
    if interval != 1:
        log.warning(
            "Graph yearly recurrence every %s years has no exchangelib equivalent; reading it as yearly",
            interval,
        )


__all__ = [
    "AbsoluteMonthlyPattern",
    "AbsoluteYearlyPattern",
    "BOUNDARY_CLASSES",
    "Boundary",
    "DailyPattern",
    "DailyRegeneration",
    "DeletedOccurrence",
    "EndDatePattern",
    "FirstOccurrence",
    "LastOccurrence",
    "MonthlyRegeneration",
    "NoEndPattern",
    "NumberedPattern",
    "Occurrence",
    "PATTERN_CLASSES",
    "Pattern",
    "REGENERATION_CLASSES",
    "Recurrence",
    "Regeneration",
    "RelativeMonthlyPattern",
    "RelativeYearlyPattern",
    "TaskRecurrence",
    "WeeklyPattern",
    "WeeklyRegeneration",
    "YearlyRegeneration",
]
