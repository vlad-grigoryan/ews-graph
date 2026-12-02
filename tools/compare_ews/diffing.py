"""Compare the normalised results of one step and write the text report.

Differences (each one makes the run exit 1):
- error:                    the step raised on one side (or both); nothing else is compared then
- item_error:               exchangelib returned an exception object in place of an item
- missing_in_ewsgraph:      an item/folder only exchangelib returned
- missing_in_exchangelib:   an item/folder only ewsgraph returned
- field:                    the same item/folder, a different normalised value
- count:                    count() differs
- text:                     tree() draws another tree
- order:                    the common items come back in another order (ties on the sort value allowed)
Notes never fail the run: repeated or missing message ids, folders skipped as not mail folders, a step
that returned nothing on both sides, ties at the slice cut-off.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from itertools import groupby
from typing import Any

from .normalize import (
    FolderSet,
    ItemSet,
    is_calendar_folder_class,
    is_contact_folder_class,
    is_mail_folder_class,
)
from .scenarios import Ref, Step

SIDES = ("exchangelib", "ewsgraph")

ERROR = "error"
ITEM_ERROR = "item_error"
MISSING_IN_EWSGRAPH = "missing_in_ewsgraph"
MISSING_IN_EXCHANGELIB = "missing_in_exchangelib"
FIELD = "field"
COUNT = "count"
TEXT = "text"
ORDER = "order"


@dataclass
class SideResult:
    """What one library produced for one step: a value (ItemSet, FolderSet, int) or an error text."""

    value: Any = None
    error: str | None = None


@dataclass(frozen=True)
class Difference:
    kind: str
    key: str | None = None
    field: str | None = None
    exchangelib: Any = None
    ewsgraph: Any = None
    detail: str = ""

    def describe(self) -> str:
        if self.kind in (ERROR, ITEM_ERROR, ORDER):
            return self.detail
        if self.kind == MISSING_IN_EWSGRAPH:
            return f"missing in ewsgraph: {self.key}{self.detail}"
        if self.kind == MISSING_IN_EXCHANGELIB:
            return f"missing in exchangelib: {self.key}{self.detail}"
        if self.kind == FIELD:
            return f"{self.field} of {self.key}: {self._values()}"
        if self.kind == COUNT:
            return f"count: {self._values()}"
        if self.kind == TEXT:
            return "tree:\n" + _side_by_side(self.exchangelib, self.ewsgraph)
        return f"{self.kind}: {self.detail}"

    def _values(self) -> str:
        a, b = self.exchangelib, self.ewsgraph
        if isinstance(a, str) and isinstance(b, str) and max(len(a), len(b)) > 2 * EXCERPT:
            # long texts (bodies): show both around the first character that differs
            pairs = enumerate(zip(a, b, strict=False))  # texts of different lengths: stop at the shorter
            at = next((i for i, (x, y) in pairs if x != y), min(len(a), len(b)))
            start = max(0, at - EXCERPT // 2)

            def cut(text: str) -> str:
                return f"{text[start:start + EXCERPT]!r} ({len(text)} chars)"

            return f"first difference at char {at}: exchangelib {cut(a)}, ewsgraph {cut(b)}"
        return f"exchangelib {a!r}, ewsgraph {b!r}"


EXCERPT = 80  # characters of each side shown for a long text difference


def _side_by_side(left: Any, right: Any) -> str:
    """Two drawn trees, line by line, the differing lines marked."""
    a, b = str(left).split("\n"), str(right).split("\n")
    width = max(len(line) for line in a)
    rows = []
    for i in range(max(len(a), len(b))):
        x = a[i] if i < len(a) else ""
        y = b[i] if i < len(b) else ""
        rows.append(f"      {'  ' if x == y else '! '}{x.ljust(width)} | {y}")
    return "      (exchangelib | ewsgraph)\n" + "\n".join(rows)


@dataclass
class StepOutcome:
    step: Step
    exchangelib: SideResult
    ewsgraph: SideResult
    differences: list[Difference] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    sizes: tuple[int, int] | None = None  # items/folders compared per side (folders: after skipping)

    @property
    def same(self) -> bool:
        return not self.differences

    def summary(self) -> str:
        left, right = self.exchangelib.value, self.ewsgraph.value
        if self.exchangelib.error is not None or self.ewsgraph.error is not None:
            return "could not compare"
        if self.step.kind == "count":
            return f"count {left}" if same_value(left, right) else "the counts differ"
        if self.step.kind == "oof":
            return f"automatic replies {(left or {}).get('oof', {}).get('state')}"
        if self.step.kind == "directory":
            return f"{len(left or {})} lookups"
        if self.step.kind == "rules":
            return f"{len(left or {})} rules on the exchangelib side"
        if self.step.kind == "rooms":
            rooms = sum(len(r.get("rooms") or []) for r in (left or {}).values())
            return f"{len(left or {})} room lists, {rooms} rooms on the exchangelib side"
        if self.step.kind == "freebusy":
            events = sum(len((r or {}).get("events") or []) for r in (left or {}).values())
            return f"{len(left or {})} addresses, {events} busy periods on the exchangelib side"
        if self.step.kind == "tree":
            lines = len(str(left).split("\n"))
            return f"the same tree, {lines} folders" if left == right else "the trees differ"
        noun = "items" if self.step.kind == "items" else FOLDER_NOUNS.get(self.step.folder, "mail folders")
        if self.step.kind == "folders" and self.step.folder == "calendar":
            noun = "calendars"
        n_left, n_right = self.sizes if self.sizes is not None else (len(left), len(right))
        if n_left == n_right:
            return f"{n_left} {noun} on both sides"
        return f"exchangelib {n_left} {noun}, ewsgraph {n_right} {noun}"


def same_value(a: Any, b: Any) -> bool:
    """Equality that keeps True apart from 1 and 1.0 apart from 1, also inside lists."""
    if isinstance(a, list) and isinstance(b, list):
        return len(a) == len(b) and all(same_value(x, y) for x, y in zip(a, b, strict=True))
    return type(a) is type(b) and a == b


def _context(record: dict[str, Any]) -> str:
    parts = [f"subject={record['subject']!r}"] if "subject" in record else []
    if record.get("datetime_received"):
        parts.append(f"received {record['datetime_received']}")
    return f" ({', '.join(parts)})" if parts else ""


def _compare_records(
    left: dict[str, dict[str, Any]], right: dict[str, dict[str, Any]], keys_left, keys_right, fields
) -> list[Difference]:
    diffs = [
        Difference(MISSING_IN_EWSGRAPH, key=k, detail=_context(left[k])) for k in keys_left if k not in right
    ]
    diffs += [
        Difference(MISSING_IN_EXCHANGELIB, key=k, detail=_context(right[k]))
        for k in keys_right
        if k not in left
    ]
    for key in keys_left:
        if key not in right:
            continue
        for name in fields:
            a, b = left[key].get(name), right[key].get(name)
            if not same_value(a, b):
                diffs.append(Difference(FIELD, key=key, field=name, exchangelib=a, ewsgraph=b))
    return diffs


def _sort_value(record: dict[str, Any], order_fields: tuple[str, ...]) -> tuple:
    return tuple(record.get(name) for name in order_fields)


def _order_difference(step: Step, left: ItemSet, right: ItemSet) -> Difference | None:
    """Common items in another order. Items with equal sort values may come back in any order."""
    order_fields = tuple(name.lstrip("-") for name in step.order_by)
    common_left = [k for k in left.order if k in right.records]
    common_right = [k for k in right.order if k in left.records]

    def groups(keys: list[str]) -> list[frozenset[str]]:
        # one sort value for both sides (exchangelib's); a differing value is already a field difference
        return [
            frozenset(group)
            for _, group in groupby(keys, key=lambda k: _sort_value(left.records[k], order_fields))
        ]

    if groups(common_left) == groups(common_right):
        return None
    # same keys on both sides (the common ones), so the lists have the same length
    position = next(i for i, (a, b) in enumerate(zip(common_left, common_right, strict=True)) if a != b)
    return Difference(
        ORDER,
        detail=(
            f"order by {', '.join(step.order_by)} differs at common item {position + 1}: "
            f"exchangelib {common_left[position]}, ewsgraph {common_right[position]}"
        ),
    )


def _cutoff_note(step: Step, left: ItemSet, right: ItemSet) -> str | None:
    """A note when every missing item shares the sort value of the last item of a full slice."""
    if step.limit is None or not step.order_by:
        return None
    order_fields = tuple(name.lstrip("-") for name in step.order_by)
    missing = [(left, k) for k in left.order if k not in right.records]
    missing += [(right, k) for k in right.order if k not in left.records]
    if not missing:
        return None
    for side, key in missing:
        if len(side) < step.limit or not side.order:
            return None
        last = _sort_value(side.records[side.order[-1]], order_fields)
        if _sort_value(side.records[key], order_fields) != last:
            return None
    return (
        f"the items missing on one side share the sort value of the last item of the slice [:{step.limit}]: "
        "ties at the cut-off can explain them"
    )


def diff_items(step: Step, left: ItemSet, right: ItemSet) -> tuple[list[Difference], list[str]]:
    diffs: list[Difference] = []
    notes: list[str] = []
    for side, items in zip(SIDES, (left, right), strict=True):
        diffs += [Difference(ITEM_ERROR, detail=f"{side} returned an error instead of an item: {e}")
                  for e in items.errors]
        notes += [f"{side}: {note}" for note in items.notes]
    diffs += _compare_records(left.records, right.records, left.order, right.order, step.fields)
    if step.order_by:
        order = _order_difference(step, left, right)
        if order is not None:
            diffs.append(order)
        note = _cutoff_note(step, left, right)
        if note:
            notes.append(note)
    if not left.records and not right.records and not left.errors and not right.errors:
        hint = ""
        if any(isinstance(v, Ref) for v in step.filters.values()):
            hint = " (pick a --sender with mail in this folder)"
        notes.append(f"both sides returned no items, so this step checks nothing{hint}")
    return diffs, notes


def diff_counts(left: Any, right: Any) -> list[Difference]:
    return [] if same_value(left, right) else [Difference(COUNT, exchangelib=left, ewsgraph=right)]


FOLDER_NOUNS = {"calendar": "calendars", "contacts": "contact folders"}  # what a folders step compares


def diff_folders(
    step: Step, left: FolderSet, right: FolderSet
) -> tuple[list[Difference], list[str], tuple[int, int]]:
    """Mail folders only (calendars for the calendar's children, user-made contact folders for the
    contacts' children): a name either side classes as another kind of folder (exchangelib knows
    folder_class, ewsgraph's mail folders do not) is left out on both sides and listed in a note."""
    sides = zip(SIDES, (left, right), strict=True)
    notes = [f"{side}: {note}" for side, folders in sides for note in folders.notes]
    kinds = {"calendar": is_calendar_folder_class, "contacts": is_contact_folder_class}
    kept = kinds.get(step.folder, is_mail_folder_class)
    kind = FOLDER_NOUNS.get(step.folder, "mail folders")
    skipped: dict[str, Any] = {}
    for folders in (left, right):
        for name, folder_class in folders.classes.items():
            if not kept(folder_class):
                skipped.setdefault(name, folder_class)
    if skipped:
        listed = ", ".join(f"{name} ({cls})" for name, cls in sorted(skipped.items()))
        notes.append(f"not compared, not {kind} by folder_class: {listed}")
    keys_left = sorted(k for k in left.records if k not in skipped)
    keys_right = sorted(k for k in right.records if k not in skipped)
    diffs = _compare_records(left.records, right.records, keys_left, keys_right, step.fields)
    return diffs, notes, (len(keys_left), len(keys_right))


def compare_step(step: Step, exchangelib: SideResult, ewsgraph: SideResult) -> StepOutcome:
    outcome = StepOutcome(step, exchangelib, ewsgraph)
    sides = zip(SIDES, (exchangelib, ewsgraph), strict=True)
    failed = [(side, result.error) for side, result in sides if result.error is not None]
    if failed:
        outcome.differences = [Difference(ERROR, detail=f"{side} failed: {error}") for side, error in failed]
        return outcome
    if step.kind == "items":
        outcome.differences, outcome.notes = diff_items(step, exchangelib.value, ewsgraph.value)
    elif step.kind == "count":
        outcome.differences = diff_counts(exchangelib.value, ewsgraph.value)
    elif step.kind in ("freebusy", "oof", "rooms", "directory", "rules"):
        left, right = exchangelib.value, ewsgraph.value
        outcome.differences = _compare_records(left, right, list(left), list(right), step.fields)
    elif step.kind == "tree":
        if exchangelib.value != ewsgraph.value:
            outcome.differences = [Difference(TEXT, exchangelib=exchangelib.value, ewsgraph=ewsgraph.value)]
    else:
        diffs, notes, sizes = diff_folders(step, exchangelib.value, ewsgraph.value)
        outcome.differences, outcome.notes, outcome.sizes = diffs, notes, sizes
    return outcome


def format_report(
    outcomes: list[StepOutcome], *, mailbox: str, params: dict[str, Any], max_per_step: int = 100
) -> str:
    lines = [f"exchangelib (EWS) vs ewsgraph (Microsoft Graph), mailbox {mailbox}"]
    if params:
        lines.append("run parameters: " + ", ".join(f"{k}={v}" for k, v in sorted(params.items())))
    lines.append("")
    for outcome in outcomes:
        tag = "[same]" if outcome.same else "[DIFF]"
        text = f"{tag} {outcome.step.name}: {outcome.summary()}"
        if not outcome.same:
            n = len(outcome.differences)
            text += f"; {n} difference{'s' if n != 1 else ''}"
        lines.append(text)
        for diff in outcome.differences[:max_per_step]:
            lines.append(f"         {diff.describe()}")
        hidden = len(outcome.differences) - max_per_step
        if hidden > 0:
            lines.append(f"         ... and {hidden} more")
        lines += [f"       note: {note}" for note in outcome.notes]
    differing = [o for o in outcomes if not o.same]
    lines.append("")
    if differing:
        total = sum(len(o.differences) for o in differing)
        lines.append(
            f"Result: {len(differing)} of {len(outcomes)} steps differ, {total} difference"
            f"{'s' if total != 1 else ''} in total."
        )
    else:
        lines.append(f"Result: all {len(outcomes)} steps are the same.")
    return "\n".join(lines)
