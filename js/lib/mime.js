'use strict';
// The MIME content of calendar items (iCalendar) and contacts (vCard). Graph gives it for messages only,
// so it is written here from what Graph says of the item.
const { toText } = require('./write');
const { fromICalUId } = require('./uid');
const { version } = require('../package.json');
const time = require('./time');

const escape = (value) => String(value === undefined || value === null ? '' : value).replace(/\\/g, '\\\\').replace(/\r\n|\r|\n/g, '\\n').replace(/([;,])/g, '\\$1');
const param = (value) => `"${String(value).replace(/["\r\n]/g, '')}"`;

/** Lines of at most 75 bytes, broken between characters. */
function fold(line) {
  const parts = [];
  let part = '';
  let size = 0;
  for (const char of line) {
    const length = Buffer.byteLength(char);
    if (size + length > (parts.length ? 74 : 75)) { parts.push(part); part = ''; size = 0; }
    part += char;
    size += length;
  }
  parts.push(part);
  return parts.join('\r\n ');
}
const lines = (list) => Buffer.from(`${list.filter(Boolean).map(fold).join('\r\n')}\r\n`).toString('base64');

const stamp = (instant) => new Date(instant).toISOString().replace(/[-:]|\.\d+/g, '');
const wall = (instant, zone) => time.instantToWall(instant, zone).replace(/[-:]/g, '');
const offset = (minutes) => `${minutes < 0 ? '-' : '+'}${time.pad(Math.floor(Math.abs(minutes) / 60))}${time.pad(Math.abs(minutes) % 60)}`;

/** A date property: UTC, a day, or wall time in a zone that is described in the file. */
function at(name, value, { allDay, zone }) {
  if (allDay) return `${name};VALUE=DATE:${value.dateTime.slice(0, 10).replace(/-/g, '')}`;
  const instant = time.fromGraph(value);
  return zone === 'UTC' ? `${name}:${stamp(instant)}` : `${name};TZID=${zone}:${wall(instant, zone)}`;
}
const point = (name, instant, { allDay, zone }) => (allDay ? `${name};VALUE=DATE:${wall(instant, zone).slice(0, 8)}` : zone === 'UTC' ? `${name}:${stamp(instant)}` : `${name};TZID=${zone}:${wall(instant, zone)}`);

function zoneBlock(zone, year) {
  if (zone === 'UTC') return [];
  const rules = time.rules(zone, year);
  const block = (kind, from, to, start, rule) => [`BEGIN:${kind}`, `DTSTART:${start}`, `TZOFFSETFROM:${offset(from)}`, `TZOFFSETTO:${offset(to)}`, rule, `END:${kind}`];
  const now = time.offsetAt(zone, Date.UTC(year, 0, 1));
  const parts = rules.length === 2 ? rules.flatMap((r) => {
    // The first time the rule holds: a year before, so that it covers the whole series.
    const first = time.transitions(zone, year - 1).find((t) => (t.after > t.before) === (r.after > r.before));
    const begins = first ? new Date(first.instant + first.before * 60000).toISOString().slice(0, 19).replace(/[-:]/g, '') : `${year - 1}0101T000000`;
    return block(r.after > r.before ? 'DAYLIGHT' : 'STANDARD', r.before, r.after, begins, `RRULE:FREQ=YEARLY;BYMONTH=${r.month};BYDAY=${r.occurrence}${r.weekday.slice(0, 2).toUpperCase()}`);
  }) : block('STANDARD', now, now, '16010101T000000');
  return ['BEGIN:VTIMEZONE', `TZID:${zone}`, ...parts, 'END:VTIMEZONE'];
}

const code = (day) => day.slice(0, 2).toUpperCase();
const NTH = { first: 1, second: 2, third: 3, fourth: 4, last: -1 };

function rrule({ pattern: p, range }, start, { allDay, zone }) {
  const days = (p.daysOfWeek || []).map(code).join(',');
  const nth = `BYDAY=${days};BYSETPOS=${NTH[p.index] || 1}`;
  const rule = {
    daily: ['FREQ=DAILY'], weekly: ['FREQ=WEEKLY', `BYDAY=${days}`, `WKST=${code(p.firstDayOfWeek || 'sunday')}`],
    absoluteMonthly: ['FREQ=MONTHLY', `BYMONTHDAY=${p.dayOfMonth}`], relativeMonthly: ['FREQ=MONTHLY', nth],
    absoluteYearly: ['FREQ=YEARLY', `BYMONTH=${p.month}`, `BYMONTHDAY=${p.dayOfMonth}`], relativeYearly: ['FREQ=YEARLY', `BYMONTH=${p.month}`, nth],
  }[p.type];
  if (p.interval > 1) rule.push(`INTERVAL=${p.interval}`);
  if (range.type === 'numbered') rule.push(`COUNT=${range.numberOfOccurrences}`);
  if (range.type === 'endDate') {
    const clock = allDay ? '' : time.instantToWall(start, zone).slice(10);
    rule.push(`UNTIL=${allDay ? range.endDate.replace(/-/g, '') : stamp(time.wallToInstant(range.endDate + clock, zone))}`);
  }
  return `RRULE:${rule.join(';')}`;
}

const PARTSTAT = { accepted: 'ACCEPTED', declined: 'DECLINED', tentativelyAccepted: 'TENTATIVE' };
const ROLE = { required: 'REQ-PARTICIPANT', optional: 'OPT-PARTICIPANT', resource: 'NON-PARTICIPANT' };
const CLASS = { personal: 'PRIVATE', private: 'PRIVATE', confidential: 'CONFIDENTIAL' };
const person = (name, { emailAddress: { name: who, address } }, more = '') => `${name}${who ? `;CN=${param(who)}` : ''}${more}:mailto:${address}`;

/** One VEVENT; `of` is the series' own row for a changed occurrence. */
function vevent(g, { zone, series, of }) {
  const uid = (of || g).iCalUId;
  const as = { allDay: g.isAllDay, zone: g.isAllDay ? zone.program : zone.name };
  const text = g.body ? (/^text$/i.test(g.body.contentType) ? g.body.content : toText(g.body.content || '')) : '';
  const start = time.fromGraph(g.start);
  return ['BEGIN:VEVENT', `UID:${escape(fromICalUId(uid) || uid)}`, `DTSTAMP:${stamp(Date.parse(g.lastModifiedDateTime))}`, g.createdDateTime && `CREATED:${stamp(Date.parse(g.createdDateTime))}`,
    `LAST-MODIFIED:${stamp(Date.parse(g.lastModifiedDateTime))}`, at('DTSTART', g.start, as), at('DTEND', g.end, as),
    of && point('RECURRENCE-ID', Date.parse(g.originalStart), { allDay: of.isAllDay, zone: of.isAllDay ? 'UTC' : zone.name }),
    !of && g.recurrence && rrule(g.recurrence, start, { allDay: g.isAllDay, zone: zone.name }),
    ...(series ? series.deleted.map((t) => point('EXDATE', t, as)) : []),
    `SUMMARY:${escape(g.subject)}`, text && `DESCRIPTION:${escape(text)}`, g.location && g.location.displayName && `LOCATION:${escape(g.location.displayName)}`,
    ...(g.attendees && g.attendees.length && g.organizer ? [person('ORGANIZER', g.organizer), ...g.attendees.map((a) => person('ATTENDEE', a, `;ROLE=${ROLE[a.type] || ROLE.required};PARTSTAT=${PARTSTAT[(a.status || {}).response] || 'NEEDS-ACTION'};RSVP=${g.responseRequested === false ? 'FALSE' : 'TRUE'}`))] : []),
    g.categories && g.categories.length && `CATEGORIES:${g.categories.map(escape).join(',')}`, `CLASS:${CLASS[g.sensitivity] || 'PUBLIC'}`, `PRIORITY:${{ low: 9, high: 1 }[g.importance] || 5}`,
    `TRANSP:${g.showAs === 'free' ? 'TRANSPARENT' : 'OPAQUE'}`, `STATUS:${g.isCancelled ? 'CANCELLED' : g.showAs === 'tentative' ? 'TENTATIVE' : 'CONFIRMED'}`,
    ...(g.isReminderOn ? ['BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:REMINDER', `TRIGGER;RELATED=START:-PT${g.reminderMinutesBeforeStart || 0}M`, 'END:VALARM'] : []), 'END:VEVENT'];
}

/** An event as iCalendar, base64. `series` has the deleted occurrences, `changed` the changed ones whole. */
function calendar(g, { zone: program, series, changed = [] }) {
  const name = !g.isAllDay && g.recurrence ? time.iana(g.recurrence.range.recurrenceTimeZone) || time.iana(g.originalStartTimeZone) || 'UTC' : 'UTC';
  const zone = { name, program };
  return lines(['BEGIN:VCALENDAR', 'VERSION:2.0', `PRODID:-//SD Software//ewsgraph ${version}//EN`, 'METHOD:PUBLISH', ...zoneBlock(name, Number(g.start.dateTime.slice(0, 4))),
    ...vevent(g, { zone, series }), ...changed.flatMap((row) => vevent(row, { zone, of: g })), 'END:VCALENDAR']);
}

const place = (type, a) => a && Object.values(a).some(Boolean) && `ADR;TYPE=${type}:;;${[a.street, a.city, a.state, a.postalCode, a.countryOrRegion].map(escape).join(';')}`;

/** A contact as vCard 3.0, base64. `phones` are [key, number] of the numbers Graph has as MAPI properties. */
function card(g, { phones = [], photo } = {}) {
  const EXTRA = { BusinessFax: 'WORK,FAX', HomeFax: 'HOME,FAX', OtherFax: 'FAX', Pager: 'PAGER', CarPhone: 'CAR', Isdn: 'ISDN', PrimaryPhone: 'PREF' };
  const tel = (type, list) => (list || []).filter(Boolean).map((n) => `TEL;TYPE=${type}:${escape(n)}`);
  return lines(['BEGIN:VCARD', 'VERSION:3.0', `PRODID:-//SD Software//ewsgraph ${version}//EN`,
    `N:${[g.surname, g.givenName, g.middleName, g.title, g.generation].map(escape).join(';')}`, `FN:${escape(g.displayName || g.fileAs || g.companyName)}`,
    (g.companyName || g.department) && `ORG:${[g.companyName, g.department].map(escape).join(';')}`, g.jobTitle && `TITLE:${escape(g.jobTitle)}`, g.profession && `ROLE:${escape(g.profession)}`,
    g.nickName && `NICKNAME:${escape(g.nickName)}`, ...(g.emailAddresses || []).filter((e) => e.address).map((e, n) => `EMAIL;TYPE=INTERNET${n ? '' : ',PREF'}:${escape(e.address)}`),
    ...tel('WORK,VOICE', g.businessPhones), ...tel('HOME,VOICE', g.homePhones), ...tel('CELL,VOICE', [g.mobilePhone]), ...phones.flatMap(([key, number]) => tel(EXTRA[key] || 'VOICE', [number])),
    place('WORK', g.businessAddress), place('HOME', g.homeAddress), place('POSTAL', g.otherAddress), g.businessHomePage && `URL;TYPE=WORK:${escape(g.businessHomePage)}`,
    g.birthday && `BDAY:${g.birthday.slice(0, 10)}`, g.categories && g.categories.length && `CATEGORIES:${g.categories.map(escape).join(',')}`, g.personalNotes && `NOTE:${escape(g.personalNotes)}`,
    photo && `PHOTO;TYPE=JPEG;ENCODING=B:${photo}`, g.lastModifiedDateTime && `REV:${stamp(Date.parse(g.lastModifiedDateTime))}`, 'END:VCARD']);
}

module.exports = { calendar, card };
