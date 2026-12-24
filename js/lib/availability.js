'use strict';
// GetUserAvailability, GetUserOofSettings, SetUserOofSettings.
const { tag, text, escape } = require('./xml');
const { EwsError } = require('./errors');
const { BUSY, eventTime } = require('./render');
const { rules } = require('./directory');
const { lower } = require('./write');
const { pool } = require('./graph');
const time = require('./time');

const PER_REQUEST = 20;
const DAY = 86400000;
const upper = (s) => s[0].toUpperCase() + s.slice(1);
const clock = (value) => { const [h, m] = String(value || '0:0').split(':').map(Number); return h * 60 + m; };

async function getUserAvailability(ctx, op) {
  const people = op.get('MailboxDataArray').children.map((e) => ({
    address: e.get('Email').value('Address'), type: e.value('AttendeeType') || 'Required', exclude: e.value('ExcludeConflicts') === 'true',
  }));
  const options = op.get('FreeBusyViewOptions');
  const wants = op.get('SuggestionsViewOptions');
  const windowOf = (e) => ({ from: time.parseDate(e.value('StartTime'), ctx.zone), to: time.parseDate(e.value('EndTime'), ctx.zone) });
  const shown = options && windowOf(options.get('TimeWindow'));
  const searched = wants && windowOf(wants.get('DetailedSuggestionsWindow'));
  const interval = Number((options && options.value('MergedFreeBusyIntervalInMinutes')) || 30);
  if (interval < 5 || interval > 1440) throw new EwsError('ErrorInvalidMergedFreeBusyInterval', 'The merged free/busy interval must be from 5 to 1440 minutes.');
  const windows = [shown, searched].filter(Boolean);
  const range = { from: Math.min(...windows.map((w) => w.from)), to: Math.max(...windows.map((w) => w.to)) };
  if (!(range.from < range.to)) throw new EwsError('ErrorInvalidTimeInterval', 'The time window ends before it starts.');
  const same = shown && range.from === shown.from && range.to === shown.to;
  const [rows, wider] = await Promise.all([
    schedules(ctx, people, shown || range, interval),
    searched && shown && !same ? schedules(ctx, people, range, interval) : null,
  ]);
  let content = '';
  if (options) {
    const view = options.value('RequestedView') || 'Detailed';
    content += tag('m:FreeBusyResponseArray', null, rows.map((row, n) => freeBusy(ctx, row, people[n], view)).join(''));
  }
  if (wants) content += tag('m:SuggestionsResponse', null, ctx.success('', 'm:ResponseMessage') + suggestions(ctx, wants, people, wider || rows, searched));
  return ctx.bare(content);
}

async function schedules(ctx, people, { from, to }, interval) {
  const at = (instant) => ({ dateTime: time.instantToWall(instant, ctx.zone), timeZone: ctx.zoneName });
  const parts = [];
  for (let n = 0; n < people.length; n += PER_REQUEST) parts.push(people.slice(n, n + PER_REQUEST));
  // Someone's calendar is asked through a mailbox: the program's own, or else that of the person.
  const base = ctx.mailbox || !ctx.appOnly ? ctx.base() : ctx.base(people[0].address);
  const answers = await pool(parts, async (part) => {
    const { value = [] } = await ctx.graph.post(`${base}/calendar/getSchedule`, {
      schedules: part.map((p) => p.address), startTime: at(from), endTime: at(to), availabilityViewInterval: interval,
    }, { Prefer: `outlook.timezone="${ctx.zoneName}"` });
    const same = (row, address) => row && String(row.scheduleId).toLowerCase() === address.toLowerCase();
    return part.map((p, n) => (same(value[n], p.address) ? value[n] : value.find((r) => same(r, p.address))));
  });
  return answers.flat();
}

const wall = (ctx, value) => time.instantToWall(eventTime({ v: value }, 'v'), ctx.zone);

function freeBusy(ctx, row, person, view) {
  if (!row || row.error) {
    const message = (row && row.error && row.error.message) || `Microsoft Graph gave no schedule for ${person.address}.`;
    const missing = !row || String((row.error || {}).responseCode) === '5009' || /could not be (found|resolved)|not found/i.test(message);
    return tag('m:FreeBusyResponse', null, ctx.failure(new EwsError(missing ? 'ErrorMailRecipientNotFound' : 'ErrorFreeBusyGenerationFailed', message), 'm:ResponseMessage')
      + tag('m:FreeBusyView', null, text('t:FreeBusyViewType', 'None')));
  }
  const merged = /Merged/.test(view) || view === 'Detailed';
  let inner = text('t:FreeBusyViewType', view === 'Detailed' ? 'DetailedMerged' : view) + (merged ? text('t:MergedFreeBusy', row.availabilityView) : '');
  if (view !== 'MergedOnly' && row.scheduleItems && row.scheduleItems.length) {
    inner += tag('t:CalendarEventArray', null, row.scheduleItems.map((item) => {
      const told = item.subject !== undefined || item.location !== undefined || item.isMeeting !== undefined;
      return tag('t:CalendarEvent', null, text('t:StartTime', wall(ctx, item.start)) + text('t:EndTime', wall(ctx, item.end)) + text('t:BusyType', BUSY[item.status] || 'Busy')
        + (/Detailed/.test(view) && told ? tag('t:CalendarEventDetails', null, text('t:Subject', item.subject) + text('t:Location', item.location)
          + ['IsMeeting', 'IsRecurring', 'IsException', 'IsReminderSet', 'IsPrivate'].map((name) => text(`t:${name}`, Boolean(item[lower(name)]))).join('')) : ''));
    }).join(''));
  }
  inner += workingHours(ctx, row.workingHours);
  return tag('m:FreeBusyResponse', null, ctx.success('', 'm:ResponseMessage') + tag('m:FreeBusyView', null, inner));
}

function workingHours(ctx, hours) {
  if (!hours || !(hours.daysOfWeek || []).length) return '';
  return tag('t:WorkingHours', null, zoneXml(hours.timeZone || {}, ctx) + tag('t:WorkingPeriodArray', null, tag('t:WorkingPeriod', null,
    text('t:DayOfWeek', hours.daysOfWeek.map(upper).join(' ')) + text('t:StartTimeInMinutes', clock(hours.startTime)) + text('t:EndTimeInMinutes', clock(hours.endTime)))));
}

const change = (name, bias, at) => tag(name, null, text('t:Bias', bias) + text('t:Time', at.time) + text('t:DayOrder', at.order) + text('t:Month', at.month) + text('t:DayOfWeek', at.weekday));
const two = (minutes) => `${time.pad(Math.floor(minutes / 60))}:${time.pad(minutes % 60)}:00`;

function zoneXml(value, ctx) {
  if (value.standardOffset && value.daylightOffset) {
    const at = (o) => ({ time: String(o.time).slice(0, 8), order: o.dayOccurrence, month: o.month, weekday: upper(o.dayOfWeek || 'sunday') });
    return tag('t:TimeZone', null, text('t:Bias', value.bias) + change('t:StandardTime', 0, at(value.standardOffset))
      + change('t:DaylightTime', value.daylightOffset.daylightBias || 0, at(value.daylightOffset)));
  }
  const zone = time.iana(value.name) || ctx.zone;
  const found = rules(zone);
  const at = (r) => ({ time: two(r.minute), order: r.occurrence < 0 ? 5 : r.occurrence, month: r.month, weekday: r.weekday });
  if (found.length !== 2) {
    const none = { time: '00:00:00', order: 0, month: 0, weekday: 'Sunday' };
    return tag('t:TimeZone', null, text('t:Bias', -time.offsetAt(zone, Date.now())) + change('t:StandardTime', 0, none) + change('t:DaylightTime', 0, none));
  }
  const winter = found.find((r) => r.after < r.before);
  const summer = found.find((r) => r.after > r.before);
  return tag('t:TimeZone', null, text('t:Bias', -winter.after) + change('t:StandardTime', 0, at(winter)) + change('t:DaylightTime', winter.after - summer.after, at(summer)));
}

// --- meeting times -------------------------------------------------------------------------------------------------

const QUALITIES = ['Excellent', 'Good', 'Fair', 'Poor'];
const DEFAULT_HOURS = { daysOfWeek: ['monday', 'tuesday', 'wednesday', 'thursday', 'friday'], startTime: '08:00', endTime: '17:00' };

/** Exchange proposes meeting times on the server; Graph's free/busy has all that needs. A time is
 * Excellent when nobody is busy, Good under GoodThreshold percent of attendees busy, Fair under half. */
function suggestions(ctx, wants, people, rows, { from, to }) {
  const number = (name, otherwise) => Number(wants.value(name) || otherwise);
  const length = number('MeetingDurationInMinutes', 60) * 60000;
  const most = number('MaximumResultsByDay', 10);
  const mostOutside = number('MaximumNonWorkHourResultsByDay', 0);
  const good = number('GoodThreshold', 25);
  const least = QUALITIES.indexOf(wants.value('MinimumSuggestionQuality') || 'Fair');
  const busy = rows.map((row) => ((row && row.scheduleItems) || []).filter((i) => i.status !== 'free' && i.status !== 'workingElsewhere')
    .map((i) => ({ from: time.fromGraph(i.start), to: time.fromGraph(i.end), type: BUSY[i.status] || 'Busy' })));
  const hours = (rows[0] && rows[0].workingHours && (rows[0].workingHours.daysOfWeek || []).length && rows[0].workingHours) || DEFAULT_HOURS;
  const [opens, closes] = [clock(hours.startTime), clock(hours.endTime)];
  const works = (start) => {
    const day = new Date(`${time.instantToWall(start, ctx.zone)}Z`);
    const minute = day.getUTCHours() * 60 + day.getUTCMinutes();
    return hours.daysOfWeek.includes(time.DAYS[day.getUTCDay()].toLowerCase()) && minute >= opens && minute + length / 60000 <= closes;
  };
  const days = [];
  for (let day = time.instantToWall(from, ctx.zone).slice(0, 10); time.wallToInstant(day, ctx.zone) < to; day = new Date(Date.parse(`${day}T00:00:00Z`) + DAY).toISOString().slice(0, 10)) {
    const found = [];
    const end = Math.min(to, time.wallToInstant(new Date(Date.parse(`${day}T00:00:00Z`) + DAY).toISOString().slice(0, 10), ctx.zone));
    for (let start = Math.max(from, time.wallToInstant(day, ctx.zone)); start < end; start += 1800000) {
      const clashes = busy.map((list) => list.filter((b) => b.from < start + length && b.to > start).map((b) => b.type));
      const required = people.some((p, n) => clashes[n].length && (p.type === 'Organizer' || p.exclude));
      const share = (100 * clashes.filter((c) => c.length).length) / people.length;
      const quality = share === 0 ? 0 : share < good ? 1 : share < 50 ? 2 : 3;
      if (!required && quality <= least) found.push({ start, quality, work: works(start), clashes });
    }
    const pick = (list, limit) => list.sort((a, b) => a.quality - b.quality || a.start - b.start).slice(0, limit);
    const chosen = [...pick(found.filter((f) => f.work), most), ...pick(found.filter((f) => !f.work), mostOutside)].sort((a, b) => a.start - b.start);
    const best = chosen.length ? Math.min(...chosen.map((c) => c.quality)) : 3;
    days.push(tag('t:SuggestionDayResult', null, text('t:Date', `${day}T00:00:00`) + text('t:DayQuality', QUALITIES[best])
      + (chosen.length ? tag('t:SuggestionArray', null, chosen.map((c) => tag('t:Suggestion', null, text('t:MeetingTime', time.instantToWall(c.start, ctx.zone))
        + text('t:IsWorkTime', c.work) + text('t:SuggestionQuality', QUALITIES[c.quality])
        + tag('t:AttendeeConflictDataArray', null, c.clashes.map((types, n) => (rows[n] && !rows[n].error
          ? tag('t:IndividualAttendeeConflictData', null, text('t:BusyType', types.includes('OOF') ? 'OOF' : types.includes('Busy') ? 'Busy' : types[0] || 'Free'))
          : tag('t:UnknownAttendeeConflictData'))).join('')))).join('')) : '')));
  }
  return tag('m:SuggestionDayResultArray', null, days.join(''));
}

// --- automatic replies ------------------------------------------------------------------------------------------------

const STATES = { disabled: 'Disabled', alwaysEnabled: 'Enabled', scheduled: 'Scheduled' };
const AUDIENCES = { none: 'None', contactsOnly: 'Known', all: 'All' };
const find = (map, value) => Object.keys(map).find((key) => map[key] === value);

async function getUserOofSettings(ctx, op) {
  const base = ctx.base(op.get('Mailbox').value('Address'));
  const { automaticRepliesSetting: s = {} } = await ctx.graph.get(`${base}/mailboxSettings`, { $select: 'automaticRepliesSetting' });
  const at = (value) => (value ? time.iso(time.fromGraph(value)) : '');
  const settings = text('t:OofState', STATES[s.status] || 'Disabled') + text('t:ExternalAudience', AUDIENCES[s.externalAudience] || 'None')
    + (s.scheduledStartDateTime ? tag('t:Duration', null, text('t:StartTime', at(s.scheduledStartDateTime)) + text('t:EndTime', at(s.scheduledEndDateTime))) : '')
    + tag('t:InternalReply', null, tag('t:Message', null, escape(s.internalReplyMessage || ''))) + tag('t:ExternalReply', null, tag('t:Message', null, escape(s.externalReplyMessage || '')));
  return ctx.bare(ctx.success('', 'm:ResponseMessage') + tag('t:OofSettings', null, settings) + text('m:AllowExternalOof', 'All'));
}

async function setUserOofSettings(ctx, op) {
  const base = ctx.base(op.get('Mailbox').value('Address'));
  const asked = op.get('UserOofSettings');
  const setting = { status: find(STATES, asked.value('OofState')) || 'disabled', externalAudience: find(AUDIENCES, asked.value('ExternalAudience')) || 'none' };
  const span = asked.get('Duration');
  if (span) {
    const at = (name) => ({ dateTime: time.iso(time.parseDate(span.value(name), ctx.zone)).replace(/Z$/, ''), timeZone: 'UTC' });
    setting.scheduledStartDateTime = at('StartTime');
    setting.scheduledEndDateTime = at('EndTime');
  } else if (setting.status === 'scheduled') throw new EwsError('ErrorInvalidParameter', 'A scheduled automatic reply needs a Duration.');
  for (const [name, property] of [['InternalReply', 'internalReplyMessage'], ['ExternalReply', 'externalReplyMessage']]) {
    if (asked.get(name)) setting[property] = asked.get(name).value('Message') || '';
  }
  await ctx.graph.patch(`${base}/mailboxSettings`, { automaticRepliesSetting: setting });
  return ctx.bare(ctx.success('', 'm:ResponseMessage'));
}

module.exports = { getUserAvailability, getUserOofSettings, setUserOofSettings };
