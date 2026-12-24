'use strict';
const WINDOWS = require('./timezones.json');

const formats = new Map();

function formatter(zone) {
  if (!formats.has(zone)) {
    formats.set(zone, new Intl.DateTimeFormat('en-US', {
      timeZone: zone, hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric',
      hour: 'numeric', minute: 'numeric', second: 'numeric', era: 'short',
    }));
  }
  return formats.get(zone);
}

/** The IANA name of a Windows or IANA zone name, or null when nobody knows it. */
function iana(name) {
  if (!name) return null;
  if (/^(utc|gmt|tzone:\/\/microsoft\/utc)$/i.test(name)) return 'UTC';
  const known = WINDOWS[name] || name;
  try {
    formatter(known);
    return known;
  } catch {
    return null;
  }
}

/** Minutes east of UTC of a zone at an instant. */
function offsetAt(zone, instant) {
  if (zone === 'UTC') return 0;
  const parts = {};
  for (const { type, value } of formatter(zone).formatToParts(instant)) parts[type] = value;
  const wall = Date.UTC(+parts.year, parts.month - 1, +parts.day, +parts.hour, +parts.minute, +parts.second);
  return Math.round((wall - Math.floor(instant / 1000) * 1000) / 60000);
}

const pad = (n, width = 2) => String(n).padStart(width, '0');

/** "2026-12-24T10:00:00" as an instant (ms) in a zone. A time the clocks skip moves forward. */
function wallToInstant(wall, zone) {
  const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d)(?:\.(\d+))?)?)?/.exec(wall);
  if (!m) return NaN;
  const utc = Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0), +pad((m[7] || '0').slice(0, 3)).padEnd(3, '0'));
  const first = utc - offsetAt(zone, utc) * 60000;
  const second = utc - offsetAt(zone, first) * 60000;
  if (first === second || offsetAt(zone, second) === offsetAt(zone, first)) return second;
  return Math.max(first, second);
}

/** An instant as wall time in a zone: "2026-12-24T10:00:00". */
function instantToWall(instant, zone) {
  return new Date(instant + offsetAt(zone, instant) * 60000).toISOString().slice(0, 19);
}

const HAS_ZONE = /(?:Z|[+-]\d\d:?\d\d)$/;

/** An xs:dateTime the library wrote, as an instant. Without a zone it is wall time in `zone`. */
function parseDate(value, zone = 'UTC') {
  const instant = HAS_ZONE.test(value) ? Date.parse(value) : wallToInstant(value, zone);
  return instant;
}

const iso = (instant) => new Date(instant).toISOString().replace(/\.000Z$/, 'Z');

/** Graph's {dateTime, timeZone} as an instant, or null. */
function fromGraph(value) {
  if (!value || !value.dateTime) return null;
  if (HAS_ZONE.test(value.dateTime)) return Date.parse(value.dateTime);
  return wallToInstant(value.dateTime, iana(value.timeZone) || 'UTC');
}

const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** When a zone's clocks change in a year: [{instant, before, after}] with offsets in minutes. */
function transitions(zone, year) {
  const found = [];
  let at = Date.UTC(year, 0, 1);
  let offset = offsetAt(zone, at);
  const end = Date.UTC(year + 1, 0, 1);
  const day = 86400000;
  for (let next = at + day; next <= end; at = next, next += day) {
    const later = offsetAt(zone, next);
    if (later === offset) continue;
    let low = at;
    let high = next;
    while (high - low > 60000) {
      const middle = Math.floor((low + high) / 120000) * 60000;
      if (offsetAt(zone, middle) === offset) low = middle; else high = middle;
    }
    found.push({ instant: high, before: offset, after: later });
    offset = later;
  }
  return found;
}

/** A zone's clock changes of this year as "the second Sunday of March at 02:00". */
function rules(zone, year = new Date().getUTCFullYear()) {
  return transitions(zone, year).slice(0, 2).map(({ instant, before, after }) => {
    const wall = new Date(instant + before * 60000);
    const day = wall.getUTCDate();
    const last = new Date(Date.UTC(year, wall.getUTCMonth() + 1, 0)).getUTCDate();
    return {
      before, after, month: wall.getUTCMonth() + 1, weekday: DAYS[wall.getUTCDay()], occurrence: day + 7 > last ? -1 : Math.ceil(day / 7),
      minute: wall.getUTCHours() * 60 + wall.getUTCMinutes(),
    };
  });
}

module.exports = { rules, WINDOWS, DAYS, iana, offsetAt, wallToInstant, instantToWall, parseDate, fromGraph, iso, pad, transitions };
