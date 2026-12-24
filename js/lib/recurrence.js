'use strict';
// Recurrence: EWS's <t:Recurrence> <-> Graph's patternedRecurrence.
const { tag, text } = require('./xml');
const { EwsError } = require('./errors');
const { DAYS } = require('./time');

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const GROUPS = {
  Day: DAYS, Weekday: DAYS.slice(1, 6), WeekendDay: ['Sunday', 'Saturday'],
};

const lower = (s) => s.toLowerCase();
const upper = (s) => s[0].toUpperCase() + s.slice(1);

function days(value) {
  return (value || '').split(/\s+/).filter(Boolean).flatMap((d) => GROUPS[d] || [d]).map(lower);
}

/** Days as EWS writes them: Day, Weekday and WeekendDay stand for their groups. */
function dayNames(list) {
  const set = new Set(list.map(lower));
  for (const [name, group] of Object.entries(GROUPS)) {
    if (set.size === group.length && group.every((d) => set.has(lower(d)))) return name;
  }
  return [...set].map(upper).join(' ');
}

const date = (value) => value.slice(0, 10); // "2026-12-24+04:00": the day itself

function toGraph(element, timeZone) {
  const pattern = element.children.find((c) => /(Recurrence|Regeneration)$/.test(c.name) && c.name !== 'NumberedRecurrence' && !/^(NoEnd|EndDate)Recurrence$/.test(c.name));
  const range = element.children.find((c) => /^(NoEnd|EndDate|Numbered)Recurrence$/.test(c.name));
  if (!pattern || !range) throw new EwsError('ErrorCalendarInvalidRecurrence', 'The recurrence has no pattern or no range.');
  const interval = Number(pattern.value('Interval') || 1);
  const index = lower(pattern.value('DayOfWeekIndex') || 'first');
  const week = days(pattern.value('DaysOfWeek'));
  const month = MONTHS.indexOf(pattern.value('Month')) + 1;
  const dayOfMonth = Number(pattern.value('DayOfMonth'));
  const kinds = {
    DailyRecurrence: () => ({ type: 'daily', interval }),
    WeeklyRecurrence: () => ({
      type: 'weekly', interval, daysOfWeek: week, firstDayOfWeek: lower(pattern.value('FirstDayOfWeek') || 'Sunday'),
    }),
    AbsoluteMonthlyRecurrence: () => ({ type: 'absoluteMonthly', interval, dayOfMonth }),
    RelativeMonthlyRecurrence: () => ({ type: 'relativeMonthly', interval, daysOfWeek: week, index }),
    AbsoluteYearlyRecurrence: () => ({ type: 'absoluteYearly', interval: 1, dayOfMonth, month }),
    RelativeYearlyRecurrence: () => ({ type: 'relativeYearly', interval: 1, daysOfWeek: week, index, month }),
  };
  if (!kinds[pattern.name]) {
    throw new EwsError('ErrorCalendarInvalidRecurrence', `Microsoft Graph has no ${pattern.name} (regenerating tasks).`);
  }
  const start = date(range.value('StartDate'));
  const ends = {
    NoEndRecurrence: () => ({ type: 'noEnd' }),
    EndDateRecurrence: () => ({ type: 'endDate', endDate: date(range.value('EndDate')) }),
    NumberedRecurrence: () => ({ type: 'numbered', numberOfOccurrences: Number(range.value('NumberOfOccurrences')) }),
  };
  return {
    pattern: kinds[pattern.name](),
    range: { startDate: start, ...ends[range.name](), ...(timeZone ? { recurrenceTimeZone: timeZone } : {}) },
  };
}

function toXml({ pattern, range }) {
  const interval = text('t:Interval', pattern.interval || 1);
  const week = text('t:DaysOfWeek', dayNames(pattern.daysOfWeek || []));
  const index = text('t:DayOfWeekIndex', upper(pattern.index || 'first'));
  const dayOfMonth = text('t:DayOfMonth', pattern.dayOfMonth);
  const month = text('t:Month', MONTHS[(pattern.month || 1) - 1]);
  const kinds = {
    daily: () => tag('t:DailyRecurrence', null, interval),
    weekly: () => tag('t:WeeklyRecurrence', null, interval + week + text('t:FirstDayOfWeek', upper(pattern.firstDayOfWeek || 'sunday'))),
    absoluteMonthly: () => tag('t:AbsoluteMonthlyRecurrence', null, interval + dayOfMonth),
    relativeMonthly: () => tag('t:RelativeMonthlyRecurrence', null, interval + week + index),
    absoluteYearly: () => tag('t:AbsoluteYearlyRecurrence', null, dayOfMonth + month),
    relativeYearly: () => tag('t:RelativeYearlyRecurrence', null, week + index + month),
  };
  const start = text('t:StartDate', range.startDate);
  const ends = {
    noEnd: () => tag('t:NoEndRecurrence', null, start),
    endDate: () => tag('t:EndDateRecurrence', null, start + text('t:EndDate', range.endDate)),
    numbered: () => tag('t:NumberedRecurrence', null, start + text('t:NumberOfOccurrences', range.numberOfOccurrences)),
  };
  if (!kinds[pattern.type] || !ends[range.type]) return '';
  return tag('t:Recurrence', null, kinds[pattern.type]() + ends[range.type]());
}

/** Exchange's own record of a series ([MS-OXOCAL] 2.2.1.44): the days deleted and changed, and the
 * end. Graph has no other place where a deleted occurrence shows. Days and times are minutes since
 * 1601-01-01 in the series' time zone. */
function readBlob(raw) {
  let at = 0;
  const u16 = () => { const v = raw.readUInt16LE(at); at += 2; return v; };
  const u32 = () => { const v = raw.readUInt32LE(at); at += 4; return v; };
  at += 4 + 2;
  const type = u16();
  at += 2 + 4 + 4 + 4;
  if ([1, 2, 4, 0x0a, 0x0c].includes(type)) at += 4;
  else if ([3, 0x0b].includes(type)) at += 8;
  const endType = u32();
  at += 8;
  const deleted = Array.from({ length: u32() }, u32);
  const modified = Array.from({ length: u32() }, u32);
  const startDate = u32();
  const endDate = u32();
  at += 8;
  const startOffset = u32();
  u32();
  const originals = [];
  for (let n = u16(); n > 0; n -= 1) {
    at += 8;
    originals.push(u32());
    const flags = u16();
    const skipText = () => { u16(); at += u16(); };
    if (flags & 0x0001) skipText();
    for (const bit of [0x0002, 0x0004, 0x0008]) if (flags & bit) at += 4;
    if (flags & 0x0010) skipText();
    for (const bit of [0x0020, 0x0040, 0x0080, 0x0100]) if (flags & bit) at += 4;
  }
  const changedDays = new Set(originals.map((start) => start - (start % 1440)));
  return {
    startDate,
    endDate: endType === 0x2023 || endType === 0xffffffff ? null : endDate,
    startOffset,
    deleted: deleted.filter((day) => !changedDays.has(day)).sort((a, b) => a - b),
    modified,
  };
}

module.exports = { toGraph, toXml, readBlob, days };
