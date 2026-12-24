'use strict';
// Graph's JSON as EWS's XML: which Graph properties each EWS field needs, and how it is written.
const { tag, text, escape } = require('./xml');
const { toEws, eventChangeKey, attachmentId } = require('./ids');
const time = require('./time');
const mapi = require('./mapi');
const recurrence = require('./recurrence');
const { fromICalUId } = require('./uid');
const { unsupported } = require('./errors');

const upper = (s) => (s ? s[0].toUpperCase() + s.slice(1) : s);
const bool = (value) => (value === undefined || value === null ? undefined : String(Boolean(value)));
const address = (r) => (r && r.emailAddress) || {};

function mailbox(entry, extra = '') {
  const { name, address: email } = entry || {};
  if (!name && !email) return '';
  return tag('t:Mailbox', null, text('t:Name', name || email) + text('t:EmailAddress', email)
    + text('t:RoutingType', email && email.startsWith('/') ? 'EX' : 'SMTP') + extra);
}

const recipients = (name, list) => (list && list.length ? tag(name, null, list.map((r) => mailbox(address(r))).join('')) : '');
const one = (name, recipient) => {
  const inner = mailbox(address(recipient));
  return inner ? tag(name, null, inner) : '';
};
const names = (list) => (list || []).map((r) => address(r).name || address(r).address).join('; ');
const strings = (name, list) => (list && list.length ? tag(name, null, list.map((v) => text('t:String', v)).join('')) : '');
const date = (name, value) => (value ? text(name, time.iso(Date.parse(value))) : '');
const body = (name, value) => (value ? tag(name, { BodyType: /^text$/i.test(value.contentType) ? 'Text' : 'HTML' }, value.content ? escape(value.content) : '') : '');

/** One EWS field: the Graph properties and MAPI ids it reads, its XML, and its plain value (for
 * filters and sorting checked here). `lazy` fields come only when asked for by name; `whole` ones with
 * one item read by id, but not in lists, as in EWS. */
const field = (select, xml, more = {}) => ({ select: select ? select.split(' ') : [], ids: [], xml, value: (g) => g[(select || '').split(' ')[0]], ...more });

const SIZE = 'Integer 0x0E08';
const CLASS = 'String 0x001A';
const SENSITIVITY = 'Integer 0x0036';
const SENSITIVITIES = ['Normal', 'Personal', 'Private', 'Confidential'];
const MODIFIER = 'String 0x3FFA';

const SETS = { Address: '00062004', Common: '00062008', Appointment: '00062002', Task: '00062003' };
const named = (type, set, id) => `${type} {${SETS[set]}-0000-0000-c000-000000000046} Id 0x${id.toString(16)}`;
/** A field that Graph has only as Exchange's own (MAPI) property. */
const own = (element, id, as = (v) => v, more = {}) => {
  const value = (g) => { const v = mapi.read(g, id); return v === undefined || v === null || v === '' ? undefined : as(v); };
  return field('', (g) => text(`t:${element}`, value(g)), { ids: [id], value, ...more });
};
const instant = (v) => time.iso(Date.parse(v));
const truth = (v) => /^(true|1)$/i.test(String(v));
const lazy = { lazy: true };
const REMINDER = { on: named('Boolean', 'Common', 0x8503), due: named('SystemTime', 'Common', 0x8502), before: named('Integer', 'Common', 0x8501), signal: named('SystemTime', 'Common', 0x8560) };
const MESSAGE_FLAGS = 'Integer 0x0E07';
const flagBit = (element, mask) => own(element, MESSAGE_FLAGS, (v) => Boolean(Number(v) & mask));
const guid = (raw) => { // the first three parts are little-endian
  const h = Buffer.from(raw, 'base64');
  if (h.length < 16) return undefined;
  const part = (from, to, turn) => { const b = Buffer.from(h.subarray(from, to)); return (turn ? b.reverse() : b).toString('hex'); };
  return [part(0, 4, true), part(4, 6, true), part(6, 8, true), part(8, 10), part(10, 16)].join('-');
};
const retention = (element, id) => field('', (g) => { const v = mapi.read(g, id); const tagId = v && guid(v); return tagId ? tag(`t:${element}`, { IsExplicit: 'true' }, tagId) : ''; }, { ids: [id], lazy: true });
const parentFolder = (select = '') => field(select, (g) => (g.parentFolderId ? tag('t:ParentFolderId', { Id: toEws(g.parentFolderId) }) : ''), { value: (g) => g.parentFolderId && toEws(g.parentFolderId), lazy: !select });
const responses = (list) => (list.length ? tag('t:ResponseObjects', null, list.map((name) => tag(`t:${name}`, null, tag('t:None'))).join('')) : '');

const item = {
  'item:Subject': field('subject', (g) => text('t:Subject', g.subject)),
  'item:Body': field('body', (g) => body('t:Body', g.body), { whole: true, value: (g) => g.body && g.body.content }),
  'item:NormalizedBody': field('body', (g) => body('t:NormalizedBody', g.body), { lazy: true }),
  'item:Preview': field('bodyPreview', (g) => text('t:Preview', g.bodyPreview)),
  'item:Categories': field('categories', (g) => strings('t:Categories', g.categories), { value: (g) => g.categories || [] }),
  'item:Importance': field('importance', (g) => text('t:Importance', upper(g.importance))),
  'item:DateTimeCreated': field('createdDateTime', (g) => date('t:DateTimeCreated', g.createdDateTime)),
  'item:LastModifiedTime': field('lastModifiedDateTime', (g) => date('t:LastModifiedTime', g.lastModifiedDateTime)),
  'item:HasAttachments': field('hasAttachments', (g) => text('t:HasAttachments', bool(g.hasAttachments))),
  'item:Size': field('', (g) => text('t:Size', mapi.read(g, SIZE)), { ids: [SIZE], value: (g) => Number(mapi.read(g, SIZE)) }),
  'item:LastModifiedName': field('', (g) => text('t:LastModifiedName', mapi.read(g, MODIFIER)), { ids: [MODIFIER], value: (g) => mapi.read(g, MODIFIER) }),
  'item:Attachments': field('hasAttachments body', (g, c) => attachments(g, c), { whole: true }),
  'item:IsAssociated': field('', () => text('t:IsAssociated', 'false'), { value: () => false }),
};

function attachments(g, { kind }) {
  if (!g.attachments || !g.attachments.length) return '';
  return tag('t:Attachments', null, g.attachments.map((a) => attachment(a, g.id, kind)).join(''));
}

/** An attachment's description; `content` is what follows it (the bytes, or the item). */
function attachment(a, itemId, kind, content = '', ids = {}) {
  const isItem = /itemAttachment/i.test(a['@odata.type'] || '');
  return tag(isItem ? 't:ItemAttachment' : 't:FileAttachment', null,
    tag('t:AttachmentId', { Id: attachmentId(a.id, itemId, kind), ...ids })
    + text('t:Name', a.name) + text('t:ContentType', a.contentType) + text('t:ContentId', a.contentId)
    + text('t:ContentLocation', a.contentLocation) + text('t:Size', a.size)
    + date('t:LastModifiedTime', a.lastModifiedDateTime) + text('t:IsInline', bool(a.isInline)) + (a.isContactPhoto ? text('t:IsContactPhoto', 'true') : '') + content);
}

function headers(g) {
  const list = g.internetMessageHeaders;
  if (!list || !list.length) return '';
  return tag('t:InternetMessageHeaders', null, list.map((h) => text('t:InternetMessageHeader', h.value, { HeaderName: h.name })).join(''));
}

/** The buttons of a vote ([MS-OXOMSG] 2.2.1.74): names in the message, in a code page, then in UTF-16. */
function votes(raw) {
  const names = [];
  try {
    const bytes = Buffer.from(raw, 'base64');
    const count = bytes.readUInt32LE(2);
    let at = 6;
    const kinds = [];
    for (let n = 0; n < count; n += 1) {
      kinds.push(bytes.readUInt32LE(at));
      at += 4;
      for (let k = 0; k < 4; k += 1) at += 1 + bytes.readUInt8(at); // name, class, internal, name again
      at += 4 + 1 + 4 + 4;
      kinds[n] = [kinds[n], bytes.readUInt32LE(at)];
      at += 4 + 4 + 4 + 4;
    }
    at += 2;
    for (let n = 0; n < count; n += 1) {
      const pair = [0, 1].map(() => { const size = 2 * bytes.readUInt8(at); const value = bytes.toString('utf16le', at + 1, at + 1 + size); at += 1 + size; return value; });
      if (kinds[n][0] === 4) names.push([pair[0], ['None', 'Send', 'VotingOption'][kinds[n][1]] || 'None']);
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return []; // not the record that Outlook writes
  }
  return names;
}

const VERBS = named('Binary', 'Common', 0x8520);
const VOTE = named('String', 'Common', 0x8524);
const voting = field('', (g) => {
  const options = mapi.read(g, VERBS) ? votes(mapi.read(g, VERBS)) : [];
  const answer = mapi.read(g, VOTE);
  if (!options.length && !answer) return '';
  return tag('t:VotingInformation', null, (options.length ? tag('t:UserOptions', null, options.map(([name, prompt]) => tag('t:VotingOptionData', null, text('t:DisplayName', name) + text('t:SendPrompt', prompt))).join('')) : '')
    + text('t:VotingResponse', answer));
}, { ids: [VERBS, VOTE], lazy: true });

const FLAGS = { notFlagged: 'NotFlagged', flagged: 'Flagged', complete: 'Complete' };
const flagDate = (name, value) => (value ? text(name, time.iso(time.fromGraph(value))) : '');
const from = (id, nameId, element) => field('', (g) => {
  const email = mapi.read(g, id);
  return email ? tag(element, null, mailbox({ address: email, name: mapi.read(g, nameId) })) : '';
}, { ids: [id, nameId], value: (g) => mapi.read(g, id) });

const ICONS = { 1: 'PostItem', 256: 'MailRead', 257: 'MailUnread', 261: 'MailReplied', 262: 'MailForwarded' };

const message = {
  ...item,
  'item:ParentFolderId': parentFolder('parentFolderId'),
  'item:IsSubmitted': flagBit('IsSubmitted', 0x4), 'item:IsUnmodified': flagBit('IsUnmodified', 0x2), 'item:IsFromMe': flagBit('IsFromMe', 0x20), 'item:IsResend': flagBit('IsResend', 0x80),
  'item:ReminderIsSet': field('', (g) => text('t:ReminderIsSet', truth(mapi.read(g, REMINDER.on))), { ids: [REMINDER.on], value: (g) => truth(mapi.read(g, REMINDER.on)) }),
  'item:ReminderDueBy': own('ReminderDueBy', REMINDER.due, instant),
  'item:ReminderMinutesBeforeStart': own('ReminderMinutesBeforeStart', REMINDER.before),
  'item:IconIndex': own('IconIndex', 'Integer 0x1080', (v) => ICONS[v] || 'Default', lazy),
  'item:StoreEntryId': own('StoreEntryId', 'Binary 0x0FFB', undefined, lazy),
  'item:PolicyTag': retention('PolicyTag', 'Binary 0x3019'), 'item:ArchiveTag': retention('ArchiveTag', 'Binary 0x3018'),
  'item:RetentionDate': own('RetentionDate', 'SystemTime 0x301C', instant, lazy),
  'item:WebClientEditFormQueryString': field('webLink', (g) => text('t:WebClientEditFormQueryString', g.webLink), lazy),
  'item:ResponseObjects': field('isDraft', (g) => responses(g.isDraft ? [] : ['ReplyToItem', 'ReplyAllToItem', 'ForwardItem', ...(/Meeting\.Request/i.test(itemClass(g)) ? ['AcceptItem', 'TentativelyAcceptItem', 'DeclineItem'] : [])]), { whole: true }),
  'message:VotingInformation': voting,
  'postitem:PostedTime': field('receivedDateTime', (g) => date('t:PostedTime', g.receivedDateTime), lazy),
  'item:ItemClass': field('', (g) => text('t:ItemClass', itemClass(g)), { ids: [CLASS], value: itemClass }),
  'item:Sensitivity': field('', (g) => text('t:Sensitivity', SENSITIVITIES[mapi.read(g, SENSITIVITY) || 0]), { ids: [SENSITIVITY], value: (g) => SENSITIVITIES[mapi.read(g, SENSITIVITY) || 0] }),
  'item:DateTimeReceived': field('receivedDateTime', (g) => date('t:DateTimeReceived', g.receivedDateTime)),
  'item:DateTimeSent': field('sentDateTime', (g) => date('t:DateTimeSent', g.sentDateTime)),
  'item:IsDraft': field('isDraft', (g) => text('t:IsDraft', bool(g.isDraft))),
  'item:DisplayTo': field('toRecipients', (g) => text('t:DisplayTo', names(g.toRecipients)), { value: (g) => names(g.toRecipients) }),
  'item:DisplayCc': field('ccRecipients', (g) => text('t:DisplayCc', names(g.ccRecipients)), { value: (g) => names(g.ccRecipients) }),
  'item:InReplyTo': field('', (g) => text('t:InReplyTo', mapi.read(g, 'String 0x1042')), { ids: ['String 0x1042'], value: (g) => mapi.read(g, 'String 0x1042') }),
  'item:InternetMessageHeaders': field('internetMessageHeaders', headers, { whole: true }),
  'item:ConversationId': field('conversationId', (g) => (g.conversationId ? tag('t:ConversationId', { Id: toEws(g.conversationId) }) : ''), { value: (g) => toEws(g.conversationId) }),
  'item:WebClientReadFormQueryString': field('webLink', (g) => text('t:WebClientReadFormQueryString', g.webLink)),
  'item:UniqueBody': field('uniqueBody', (g) => body('t:UniqueBody', g.uniqueBody), { lazy: true }),
  'item:Flag': field('flag', (g) => (g.flag ? tag('t:Flag', null, text('t:FlagStatus', FLAGS[g.flag.flagStatus] || 'NotFlagged')
    + flagDate('t:StartDate', g.flag.startDateTime) + flagDate('t:DueDate', g.flag.dueDateTime)
    + flagDate('t:CompleteDate', g.flag.completedDateTime)) : ''), { value: (g) => g.flag && FLAGS[g.flag.flagStatus] }),
  'message:From': field('from', (g) => one('t:From', g.from), { value: (g) => address(g.from).address }),
  'message:Sender': field('sender', (g) => one('t:Sender', g.sender), { value: (g) => address(g.sender).address }),
  'message:ToRecipients': field('toRecipients', (g) => recipients('t:ToRecipients', g.toRecipients), { value: (g) => people(g.toRecipients) }),
  'message:CcRecipients': field('ccRecipients', (g) => recipients('t:CcRecipients', g.ccRecipients), { value: (g) => people(g.ccRecipients) }),
  'message:BccRecipients': field('bccRecipients', (g) => recipients('t:BccRecipients', g.bccRecipients), { value: (g) => people(g.bccRecipients) }),
  'message:ReplyTo': field('replyTo', (g) => recipients('t:ReplyTo', g.replyTo), { value: (g) => people(g.replyTo) }),
  'message:IsRead': field('isRead', (g) => text('t:IsRead', bool(g.isRead))),
  'message:InternetMessageId': field('internetMessageId', (g) => text('t:InternetMessageId', g.internetMessageId)),
  'message:References': field('', (g) => text('t:References', mapi.read(g, 'String 0x1039')), { ids: ['String 0x1039'], value: (g) => mapi.read(g, 'String 0x1039') }),
  'message:ConversationIndex': field('conversationIndex', (g) => text('t:ConversationIndex', g.conversationIndex)),
  'message:ConversationTopic': field('', (g) => text('t:ConversationTopic', mapi.read(g, 'String 0x0070')), { ids: ['String 0x0070'], value: (g) => mapi.read(g, 'String 0x0070') }),
  'message:IsReadReceiptRequested': field('isReadReceiptRequested', (g) => text('t:IsReadReceiptRequested', bool(g.isReadReceiptRequested))),
  'message:IsDeliveryReceiptRequested': field('isDeliveryReceiptRequested', (g) => text('t:IsDeliveryReceiptRequested', bool(g.isDeliveryReceiptRequested))),
  'message:ReceivedBy': from('String 0x5D07', 'String 0x0040', 't:ReceivedBy'),
  'message:ReceivedRepresenting': from('String 0x5D08', 'String 0x0044', 't:ReceivedRepresenting'),
};

const people = (list) => (list || []).flatMap((r) => [address(r).address, address(r).name]).filter(Boolean);

function itemClass(g) {
  const known = mapi.read(g, CLASS);
  if (known) return known;
  if (/eventMessageRequest$/.test(g['@odata.type'] || '')) return 'IPM.Schedule.Meeting.Request';
  if (/eventMessageResponse$/.test(g['@odata.type'] || '')) return 'IPM.Schedule.Meeting.Resp';
  if (/eventMessage$/.test(g['@odata.type'] || '')) return 'IPM.Schedule.Meeting.Canceled';
  return 'IPM.Note';
}

function messageElement(g) {
  const name = itemClass(g);
  if (/^IPM\.Schedule\.Meeting\.Request/i.test(name)) return 't:MeetingRequest';
  if (/^IPM\.Schedule\.Meeting\.Canceled/i.test(name)) return 't:MeetingCancellation';
  if (/^IPM\.Schedule\.Meeting\.Resp/i.test(name)) return 't:MeetingResponse';
  if (/^IPM\.Schedule\.Meeting/i.test(name)) return 't:MeetingMessage';
  if (/^IPM\.Post/i.test(name)) return 't:PostItem';
  return 't:Message';
}

const BUSY = { free: 'Free', tentative: 'Tentative', busy: 'Busy', oof: 'OOF', workingElsewhere: 'WorkingElsewhere', unknown: 'NoData' };
const TYPES = { singleInstance: 'Single', occurrence: 'Occurrence', exception: 'Exception', seriesMaster: 'RecurringMaster' };
const RESPONSES = { none: 'Unknown', organizer: 'Organizer', tentativelyAccepted: 'Tentative', accepted: 'Accept', declined: 'Decline', notResponded: 'NoResponseReceived' };

/** An event's start or end. Graph keeps an all-day event at UTC midnight; EWS gives the midnight of
 * the mailbox, so it is that day in the program's time zone too. */
function eventTime(g, name, zone) {
  if (!g[name]) return null;
  if (g.isAllDay) return time.wallToInstant(g[name].dateTime.slice(0, 10), zone || 'UTC');
  return time.fromGraph(g[name]);
}

function attendees(element, type) {
  const pick = (g) => (g.attendees || []).filter((a) => (a.type || 'required') === type);
  return field('attendees', (g) => {
    const list = pick(g);
    return list.length ? tag(element, null, list.map((a) => tag('t:Attendee', null, mailbox(a.emailAddress)
      + text('t:ResponseType', RESPONSES[(a.status || {}).response] || 'Unknown')
      + (a.status && a.status.time && !a.status.time.startsWith('0001') ? date('t:LastResponseTime', a.status.time) : ''))).join('')) : '';
  }, { value: (g) => people(pick(g)) });
}

const zoneElement = (name, id) => (id ? tag(name, { Id: id, Name: id }) : '');
const duration = (minutes) => `P${Math.floor(minutes / 1440) ? `${Math.floor(minutes / 1440)}D` : ''}T${Math.floor((minutes % 1440) / 60)}H${minutes % 60}M`;

const location = (g) => {
  const { displayName, address: at = {}, coordinates: point = {}, locationUri } = g.location || {};
  const inner = [['Street', at && at.street], ['City', at && at.city], ['State', at && at.state], ['Country', at && at.countryOrRegion], ['PostalCode', at && at.postalCode],
    ['Latitude', point && point.latitude], ['Longitude', point && point.longitude], ['Accuracy', point && point.accuracy], ['Altitude', point && point.altitude],
    ['AltitudeAccuracy', point && point.altitudeAccuracy], ['LocationUri', locationUri]].map(([name, value]) => (value === undefined || value === null || value === '' ? '' : text(`t:${name}`, value))).join('');
  return displayName || inner ? tag('t:EnhancedLocation', null, text('t:DisplayName', displayName) + tag('t:PostalAddress', null, inner + text('t:LocationSource', 'None'))) : '';
};
/** The meetings beside or over one, which c.near holds. */
const near = (name, list) => field('', (g, c) => (c.near && c.near[list].length ? tag(`t:${name}`, null, c.near[list].map((row) => tag('t:CalendarItem', null, itemId(row, 'events')
  + ['item:Subject', 'calendar:Start', 'calendar:End', 'calendar:LegacyFreeBusyStatus', 'calendar:Location'].map((uri) => event[uri].xml(row, c)).join(''))).join('')) : ''), { lazy: true, whole: true, near: true });
const nearCount = (name, list) => field('', (g, c) => (c.near ? text(`t:${name}`, c.near[list].length) : ''), { lazy: true, whole: true, near: true });
const CONFERENCE = named('Integer', 'Appointment', 0x8241);
const NETSHOW = named('String', 'Appointment', 0x8248);
const WORKSPACE = named('String', 'Appointment', 0x8209);

const event = {
  ...item,
  'item:ParentFolderId': parentFolder(),
  'item:ResponseObjects': field('isOrganizer attendees isCancelled', (g) => responses(g.isOrganizer === false
    ? ['AcceptItem', 'TentativelyAcceptItem', 'DeclineItem', 'ReplyToItem', 'ReplyAllToItem', 'ForwardItem']
    : [...((g.attendees || []).length && !g.isCancelled ? ['CancelCalendarItem', 'ReplyAllToItem'] : []), 'ForwardItem']), { whole: true }),
  'item:RetentionDate': own('RetentionDate', 'SystemTime 0x301C', instant, lazy),
  'calendar:EnhancedLocation': field('location', location, lazy),
  'calendar:ConflictingMeetingCount': nearCount('ConflictingMeetingCount', 'conflicting'), 'calendar:AdjacentMeetingCount': nearCount('AdjacentMeetingCount', 'adjacent'),
  'calendar:ConflictingMeetings': near('ConflictingMeetings', 'conflicting'), 'calendar:AdjacentMeetings': near('AdjacentMeetings', 'adjacent'),
  'calendar:AppointmentSequenceNumber': own('AppointmentSequenceNumber', named('Integer', 'Appointment', 0x8201)),
  'calendar:ConferenceType': own('ConferenceType', CONFERENCE, undefined, lazy), 'calendar:NetShowUrl': own('NetShowUrl', NETSHOW, undefined, lazy),
  'calendar:MeetingWorkspaceUrl': own('MeetingWorkspaceUrl', WORKSPACE, undefined, lazy),
  'calendar:DateTimeStamp': own('DateTimeStamp', 'SystemTime {6ed8da90-450b-101b-98da-00aa003f1305} Id 0x1a', instant, lazy),
  'item:ItemClass': field('type', (g) => text('t:ItemClass', /occurrence|exception/.test(g.type || '') ? 'IPM.Appointment.Occurrence' : 'IPM.Appointment'), { value: () => 'IPM.Appointment' }),
  'item:Sensitivity': field('sensitivity', (g) => text('t:Sensitivity', upper(g.sensitivity)), { value: (g) => upper(g.sensitivity) }),
  'item:DateTimeReceived': field('createdDateTime', (g) => date('t:DateTimeReceived', g.createdDateTime)),
  'item:DateTimeSent': field('createdDateTime', (g) => date('t:DateTimeSent', g.createdDateTime)),
  'item:IsDraft': field('isDraft', (g) => text('t:IsDraft', bool(g.isDraft))),
  'item:DisplayTo': field('attendees', (g) => text('t:DisplayTo', names((g.attendees || []).filter((a) => a.type !== 'optional')))),
  'item:DisplayCc': field('attendees', (g) => text('t:DisplayCc', names((g.attendees || []).filter((a) => a.type === 'optional')))),
  'item:ReminderIsSet': field('isReminderOn', (g) => text('t:ReminderIsSet', bool(g.isReminderOn))),
  'item:ReminderMinutesBeforeStart': field('reminderMinutesBeforeStart', (g) => text('t:ReminderMinutesBeforeStart', g.reminderMinutesBeforeStart)),
  'item:ReminderDueBy': field('start isAllDay', (g, c) => text('t:ReminderDueBy', time.iso(eventTime(g, 'start', c.zone)))),
  'item:WebClientReadFormQueryString': field('webLink', (g) => text('t:WebClientReadFormQueryString', g.webLink)),
  'calendar:Start': field('start isAllDay', (g, c) => text('t:Start', time.iso(eventTime(g, 'start', c.zone))), { value: (g, c) => eventTime(g, 'start', c && c.zone) }),
  'calendar:End': field('end isAllDay', (g, c) => text('t:End', time.iso(eventTime(g, 'end', c.zone))), { value: (g, c) => eventTime(g, 'end', c && c.zone) }),
  'calendar:OriginalStart': field('originalStart type', (g) => (/occurrence|exception/.test(g.type || '') ? date('t:OriginalStart', g.originalStart) : '')),
  'calendar:IsAllDayEvent': field('isAllDay', (g) => text('t:IsAllDayEvent', bool(g.isAllDay))),
  'calendar:LegacyFreeBusyStatus': field('showAs', (g) => text('t:LegacyFreeBusyStatus', BUSY[g.showAs] || 'NoData'), { value: (g) => BUSY[g.showAs] }),
  'calendar:Location': field('location', (g) => text('t:Location', (g.location || {}).displayName), { value: (g) => (g.location || {}).displayName }),
  'calendar:IsMeeting': field('attendees isOrganizer', (g) => text('t:IsMeeting', bool((g.attendees || []).length || g.isOrganizer === false)), { value: (g) => Boolean((g.attendees || []).length) }),
  'calendar:IsCancelled': field('isCancelled', (g) => text('t:IsCancelled', bool(g.isCancelled))),
  'calendar:IsRecurring': field('type', (g) => text('t:IsRecurring', bool(/occurrence|exception/.test(g.type || ''))), { value: (g) => /occurrence|exception/.test(g.type || '') }),
  'calendar:MeetingRequestWasSent': field('attendees isOrganizer', (g) => text('t:MeetingRequestWasSent', bool(g.isOrganizer && (g.attendees || []).length))),
  'calendar:IsResponseRequested': field('responseRequested', (g) => text('t:IsResponseRequested', bool(g.responseRequested))),
  'calendar:CalendarItemType': field('type', (g) => text('t:CalendarItemType', TYPES[g.type]), { value: (g) => TYPES[g.type] }),
  'calendar:MyResponseType': field('responseStatus', (g) => text('t:MyResponseType', RESPONSES[(g.responseStatus || {}).response] || 'Unknown'), { value: (g) => RESPONSES[(g.responseStatus || {}).response] }),
  'calendar:AppointmentReplyTime': field('responseStatus', (g) => {
    const at = (g.responseStatus || {}).time;
    return at && !at.startsWith('0001') ? date('t:AppointmentReplyTime', at) : '';
  }),
  'calendar:Organizer': field('organizer', (g) => one('t:Organizer', g.organizer), { value: (g) => address(g.organizer).address }),
  'calendar:RequiredAttendees': attendees('t:RequiredAttendees', 'required'),
  'calendar:OptionalAttendees': attendees('t:OptionalAttendees', 'optional'),
  'calendar:Resources': attendees('t:Resources', 'resource'),
  'calendar:Duration': field('start end isAllDay', (g, c) => text('t:Duration', duration(Math.round((eventTime(g, 'end', c.zone) - eventTime(g, 'start', c.zone)) / 60000)))),
  'calendar:TimeZone': field('originalStartTimeZone', (g) => text('t:TimeZone', g.originalStartTimeZone)),
  'calendar:StartTimeZone': field('originalStartTimeZone', (g) => zoneElement('t:StartTimeZone', g.originalStartTimeZone)),
  'calendar:EndTimeZone': field('originalEndTimeZone', (g) => zoneElement('t:EndTimeZone', g.originalEndTimeZone)),
  'calendar:AppointmentState': field('attendees isOrganizer isCancelled', (g) => text('t:AppointmentState',
    ((g.attendees || []).length || g.isOrganizer === false ? 1 : 0) + (g.isOrganizer === false ? 2 : 0) + (g.isCancelled ? 4 : 0))),
  'calendar:Recurrence': field('recurrence', (g) => (g.recurrence ? recurrence.toXml(g.recurrence) : '')),
  'calendar:UID': field('iCalUId', (g) => text('t:UID', fromICalUId(g.iCalUId)), { value: (g) => fromICalUId(g.iCalUId) }),
  'calendar:RecurrenceId': field('originalStart type', (g) => (/occurrence|exception/.test(g.type || '') ? date('t:RecurrenceId', g.originalStart) : '')),
  'calendar:AllowNewTimeProposal': field('allowNewTimeProposals', (g) => text('t:AllowNewTimeProposal', bool(g.allowNewTimeProposals))),
  'calendar:IsOnlineMeeting': field('isOnlineMeeting', (g) => text('t:IsOnlineMeeting', bool(g.isOnlineMeeting))),
  'calendar:JoinOnlineMeetingUrl': field('onlineMeeting onlineMeetingUrl', (g) => text('t:JoinOnlineMeetingUrl', (g.onlineMeeting || {}).joinUrl || g.onlineMeetingUrl)),
  'calendar:FirstOccurrence': field('type', (g, c) => occurrence('t:FirstOccurrence', c.series && c.series.first, c.zone), { series: true, whole: true }),
  'calendar:LastOccurrence': field('type', (g, c) => occurrence('t:LastOccurrence', c.series && c.series.last, c.zone), { series: true, whole: true }),
  'calendar:ModifiedOccurrences': field('type', (g, c) => (c.series && c.series.modified.length
    ? tag('t:ModifiedOccurrences', null, c.series.modified.map((o) => occurrence('t:Occurrence', o, c.zone)).join('')) : ''), { series: true, whole: true }),
  'calendar:DeletedOccurrences': field('type', (g, c) => (c.series && c.series.deleted.length
    ? tag('t:DeletedOccurrences', null, c.series.deleted.map((at) => tag('t:DeletedOccurrence', null, text('t:Start', time.iso(at)))).join('')) : ''), { series: true, whole: true }),
};

function occurrence(name, row, zone) {
  if (!row) return '';
  return tag(name, null, tag('t:ItemId', { Id: toEws(row.id), ChangeKey: eventChangeKey(row.changeKey) })
    + text('t:Start', time.iso(eventTime(row, 'start', zone))) + text('t:End', time.iso(eventTime(row, 'end', zone)))
    + date('t:OriginalStart', row.originalStart));
}

const plain = (element, property) => field(property, (g) => text(`t:${element}`, g[property]));
const entry = (key, value) => text('t:Entry', value, { Key: key });
const entries = (name, list) => (list.join('') ? tag(name, null, list.join('')) : '');
const PLACES = { Business: 'businessAddress', Home: 'homeAddress', Other: 'otherAddress' };
const PLACE_PARTS = { Street: 'street', City: 'city', State: 'state', CountryOrRegion: 'countryOrRegion', PostalCode: 'postalCode' };
const NAME_PARTS = {
  Title: 'title', FirstName: 'givenName', MiddleName: 'middleName', LastName: 'surname', Suffix: 'generation', Initials: 'initials',
  FullName: 'displayName', Nickname: 'nickName', YomiFirstName: 'yomiGivenName', YomiLastName: 'yomiSurname',
};
const CONTACT_TEXT = {
  FileAs: 'fileAs', DisplayName: 'displayName', GivenName: 'givenName', Initials: 'initials', MiddleName: 'middleName', Nickname: 'nickName',
  CompanyName: 'companyName', AssistantName: 'assistantName', BusinessHomePage: 'businessHomePage', Department: 'department',
  Generation: 'generation', JobTitle: 'jobTitle', Manager: 'manager', OfficeLocation: 'officeLocation', Profession: 'profession',
  SpouseName: 'spouseName', Surname: 'surname',
};

// Phones that a contact in Graph has only as MAPI properties.
const PHONES = {
  AssistantPhone: '3A2E', BusinessFax: '3A24', Callback: '3A02', CarPhone: '3A1E', CompanyMainPhone: '3A57', HomeFax: '3A25', Isdn: '3A2D', OtherFax: '3A23',
  OtherTelephone: '3A1F', Pager: '3A21', PrimaryPhone: '3A1A', RadioPhone: '3A1D', Telex: '3A2C', TtyTddPhone: '3A4B',
};
for (const key of Object.keys(PHONES)) PHONES[key] = `String 0x${PHONES[key]}`;
const phonesOf = (g) => Object.entries(PHONES).map(([key, id]) => [key, mapi.read(g, id)]).filter(([, value]) => value);
const PICTURE = named('Boolean', 'Address', 0x8015);
const hasPicture = (g) => truth(mapi.read(g, PICTURE));
const FILE_UNDER = named('Integer', 'Address', 0x8006);
const FILE_AS = {
  None: -1, LastCommaFirst: 0x8017, CompanyLastCommaFirst: 0x8018, LastCommaFirstCompany: 0x8019, LastFirst: 0x8030, LastSpaceFirst: 0x8031, CompanyLastFirst: 0x8032,
  CompanyLastSpaceFirst: 0x8033, LastFirstCompany: 0x8034, LastSpaceFirstCompany: 0x8035, LastFirstMiddleSuffix: 0x8036, FirstSpaceLast: 0x8037, LastFirstSuffix: 0x8038,
  DisplayName: 0x3001, FirstName: 0x3A06, LastName: 0x3A11, Company: 0x3A16, Empty: 0,
};
const fileAsName = (value) => (Object.entries(FILE_AS).find(([, id]) => id === (Number(value) | 0)) || ['None'])[0]; // eslint-disable-line no-bitwise
const POSTAL = named('Integer', 'Address', 0x8022);
const POSTALS = ['None', 'Home', 'Business', 'Other'];
const MILEAGE = named('String', 'Common', 0x8534);
const WEDDING = 'SystemTime 0x3A41';
const COMPANIES = named('StringArray', 'Common', 0x8539);
const renamed = (element, property) => field(property, (g) => text(`t:${element}`, g[property]), lazy);

const contact = {
  ...Object.fromEntries(Object.entries(CONTACT_TEXT).map(([name, property]) => [`contacts:${name}`, plain(name, property)])),
  'item:Subject': field('displayName', (g) => text('t:Subject', g.displayName)),
  'item:Body': field('personalNotes', (g) => body('t:Body', { contentType: 'text', content: g.personalNotes }), { whole: true }),
  'item:Categories': item['item:Categories'],
  'item:DateTimeCreated': item['item:DateTimeCreated'],
  'item:LastModifiedTime': item['item:LastModifiedTime'],
  'item:ItemClass': field('', () => text('t:ItemClass', 'IPM.Contact'), { value: (g) => (g.isGroup ? 'IPM.DistList' : 'IPM.Contact') }),
  'item:HasAttachments': field('', (g) => text('t:HasAttachments', bool(hasPicture(g))), { ids: [PICTURE], value: hasPicture }),
  'item:Attachments': field('', (g, c) => attachments(g, c), { ids: [PICTURE], whole: true }),
  'item:Size': { ...item['item:Size'], ...lazy }, 'item:LastModifiedName': { ...item['item:LastModifiedName'], ...lazy },
  'item:Sensitivity': { ...message['item:Sensitivity'], ...lazy }, 'item:Importance': own('Importance', 'Integer 0x0017', (v) => ['Low', 'Normal', 'High'][v], lazy),
  'contacts:HasPicture': field('', (g) => text('t:HasPicture', bool(hasPicture(g))), { ids: [PICTURE], value: hasPicture }),
  'contacts:FileAsMapping': own('FileAsMapping', FILE_UNDER, fileAsName), 'contacts:PostalAddressIndex': own('PostalAddressIndex', POSTAL, (v) => POSTALS[v] || 'None'),
  'contacts:Mileage': own('Mileage', MILEAGE), 'contacts:WeddingAnniversary': own('WeddingAnniversary', WEDDING, instant),
  'contacts:Companies': field('', (g) => strings('t:Companies', mapi.read(g, COMPANIES)), { ids: [COMPANIES], value: (g) => mapi.read(g, COMPANIES) || [] }),
  'contacts:ContactSource': field('', () => text('t:ContactSource', 'Store'), lazy),
  'contacts:PhoneticFirstName': renamed('PhoneticFirstName', 'yomiGivenName'), 'contacts:PhoneticLastName': renamed('PhoneticLastName', 'yomiSurname'), 'contacts:Notes': renamed('Notes', 'personalNotes'),
  'item:ParentFolderId': message['item:ParentFolderId'],
  'contacts:CompleteName': field(Object.values(NAME_PARTS).join(' '), (g) => {
    const inner = Object.entries(NAME_PARTS).map(([name, property]) => text(`t:${name}`, g[property])).join('');
    return inner ? tag('t:CompleteName', null, inner) : '';
  }),
  'contacts:EmailAddresses': field('emailAddresses', (g) => entries('t:EmailAddresses', (g.emailAddresses || []).slice(0, 3)
    .map((e, n) => text('t:Entry', e.address, { Key: `EmailAddress${n + 1}`, Name: e.name, RoutingType: 'SMTP' }))),
  { value: (g) => (g.emailAddresses || []).map((e) => e.address) }),
  'contacts:PhysicalAddresses': field(Object.values(PLACES).join(' '), (g) => entries('t:PhysicalAddresses', Object.entries(PLACES).map(([key, property]) => {
    const inner = Object.entries(PLACE_PARTS).map(([name, part]) => text(`t:${name}`, (g[property] || {})[part])).join('');
    return inner ? tag('t:Entry', { Key: key }, inner) : '';
  }))),
  'contacts:PhoneNumbers': field('businessPhones homePhones mobilePhone', (g) => entries('t:PhoneNumbers', [
    ...(g.businessPhones || []).slice(0, 2).map((v, n) => entry(n ? 'BusinessPhone2' : 'BusinessPhone', v)),
    ...(g.homePhones || []).slice(0, 2).map((v, n) => entry(n ? 'HomePhone2' : 'HomePhone', v)),
    entry('MobilePhone', g.mobilePhone), ...phonesOf(g).map(([key, value]) => entry(key, value)),
  ]), { ids: Object.values(PHONES), value: (g) => [...(g.businessPhones || []), ...(g.homePhones || []), g.mobilePhone, ...phonesOf(g).map(([, value]) => value)].filter(Boolean) }),
  'contacts:ImAddresses': field('imAddresses', (g) => entries('t:ImAddresses', (g.imAddresses || []).slice(0, 3).map((v, n) => entry(`ImAddress${n + 1}`, v))), { value: (g) => g.imAddresses || [] }),
  'contacts:Children': field('children', (g) => strings('t:Children', g.children), { value: (g) => g.children || [] }),
  'contacts:Birthday': field('birthday', (g) => date('t:Birthday', g.birthday)),
};

const MEMBER_TYPES = { mailbox: 'Mailbox', oneOff: 'OneOff', contact: 'Contact', privateDL: 'PrivateDL' };
const memberAddress = (m) => (String(m.id || '').includes('@') ? String(m.id).replace(/^smtp:/i, '') : undefined);

/** A member of a contact group as a <t:Mailbox>. */
const memberBox = (m) => tag('t:Mailbox', null, text('t:Name', m.displayName || memberAddress(m)) + text('t:EmailAddress', memberAddress(m)) + text('t:RoutingType', memberAddress(m) && 'SMTP')
  + text('t:MailboxType', MEMBER_TYPES[m.type] || 'Unknown') + (m.listId ? tag('t:ItemId', { Id: toEws(m.listId) }) : ''));

const group = {
  'item:Subject': contact['item:Subject'],
  'item:Body': field('notes', (g) => body('t:Body', { contentType: 'text', content: g.notes }), { whole: true, value: (g) => g.notes }),
  'item:Categories': item['item:Categories'],
  'item:DateTimeCreated': item['item:DateTimeCreated'],
  'item:LastModifiedTime': item['item:LastModifiedTime'],
  'item:ItemClass': field('', () => text('t:ItemClass', 'IPM.DistList'), { value: () => 'IPM.DistList' }),
  'item:HasAttachments': field('', () => text('t:HasAttachments', 'false'), { value: () => false }),
  'item:ParentFolderId': message['item:ParentFolderId'],
  'contacts:DisplayName': contact['contacts:DisplayName'],
  'contacts:FileAs': field('displayName', (g) => text('t:FileAs', g.displayName)),
  'distributionlist:Members': field('', (g) => ((g.members || []).length ? tag('t:Members', null, g.members.map((m) => tag('t:Member', { Key: m.id }, memberBox(m) + text('t:Status', 'Normal'))).join('')) : ''), { whole: true }),
};

const STATUSES = { notStarted: 'NotStarted', inProgress: 'InProgress', completed: 'Completed', waitingOnOthers: 'WaitingOnOthers', deferred: 'Deferred' };
const DESCRIPTIONS = { notStarted: 'Not Started', inProgress: 'In Progress', completed: 'Completed', waitingOnOthers: 'Waiting on someone else', deferred: 'Deferred' };
const DONE = 'Double {00062003-0000-0000-c000-000000000046} Id 0x8102'; // what Outlook keeps, a fraction
const percent = (g) => (g.status === 'completed' ? 100 : Math.round(Number(mapi.read(g, DONE) || 0) * 100));
const day = (name, property) => field(property, (g) => (g[property] ? text(`t:${name}`, time.iso(time.fromGraph(g[property]))) : ''), { value: (g) => time.fromGraph(g[property]) });

const task = {
  'item:Subject': field('title', (g) => text('t:Subject', g.title)),
  'item:Body': { ...item['item:Body'], whole: false },
  'item:Categories': item['item:Categories'],
  'item:Importance': item['item:Importance'],
  'item:DateTimeCreated': item['item:DateTimeCreated'],
  'item:LastModifiedTime': item['item:LastModifiedTime'],
  'item:HasAttachments': item['item:HasAttachments'],
  'item:ItemClass': field('', () => text('t:ItemClass', 'IPM.Task'), { value: () => 'IPM.Task' }),
  'item:ReminderIsSet': field('isReminderOn', (g) => text('t:ReminderIsSet', bool(g.isReminderOn))),
  'item:ReminderDueBy': day('ReminderDueBy', 'reminderDateTime'),
  'task:Status': field('status', (g) => text('t:Status', STATUSES[g.status]), { value: (g) => STATUSES[g.status] }),
  'task:IsComplete': field('status', (g) => text('t:IsComplete', bool(g.status === 'completed')), { value: (g) => g.status === 'completed' }),
  'task:PercentComplete': field('status', (g) => text('t:PercentComplete', percent(g)), { ids: [DONE], value: percent }),
  'task:DueDate': day('DueDate', 'dueDateTime'),
  'task:StartDate': day('StartDate', 'startDateTime'),
  'task:CompleteDate': day('CompleteDate', 'completedDateTime'),
  'item:ParentFolderId': parentFolder(),
  'item:Attachments': field('hasAttachments', (g, c) => attachments(g, c), { whole: true }),
  'item:Size': { ...item['item:Size'], ...lazy }, 'item:LastModifiedName': { ...item['item:LastModifiedName'], ...lazy }, 'item:Sensitivity': { ...message['item:Sensitivity'], ...lazy },
  'task:ActualWork': own('ActualWork', named('Integer', 'Task', 0x8110)), 'task:TotalWork': own('TotalWork', named('Integer', 'Task', 0x8111)),
  'task:BillingInformation': own('BillingInformation', named('String', 'Common', 0x8535)), 'task:Mileage': own('Mileage', MILEAGE),
  'task:Owner': own('Owner', named('String', 'Task', 0x811f)), 'task:Delegator': own('Delegator', named('String', 'Task', 0x8121)),
  'task:AssignedTime': own('AssignedTime', named('SystemTime', 'Task', 0x8115), instant, lazy), 'task:ChangeCount': own('ChangeCount', named('Integer', 'Task', 0x8112), undefined, lazy),
  'task:IsTeamTask': own('IsTeamTask', named('Boolean', 'Task', 0x8103), truth, lazy),
  'task:StatusDescription': field('status', (g) => text('t:StatusDescription', DESCRIPTIONS[g.status])),
  'task:Recurrence': field('recurrence', (g) => (g.recurrence && g.recurrence.pattern ? recurrence.toXml(g.recurrence) : '')),
  'task:IsRecurring': field('recurrence', (g) => text('t:IsRecurring', bool(g.recurrence)), { value: (g) => Boolean(g.recurrence) }),
};

const FIELDS = { messages: message, events: event, contacts: contact, tasks: task, groups: group };
const ELEMENTS = { events: () => 't:CalendarItem', contacts: () => 't:Contact', tasks: () => 't:Task', groups: () => 't:DistributionList', messages: messageElement };

const changeKey = (g, kind) => (kind === 'events' ? eventChangeKey(g.changeKey) : g.changeKey && toEws(g.changeKey));
const itemId = (g, kind, name = 't:ItemId') => tag(name, { Id: toEws(g.id), ChangeKey: changeKey(g, kind) });

/** What an ItemShape asks for: {fields: [uri], extended: [attrs], lazy: Set, bodyType, mime}. */
function readShape(element, { summary } = {}) {
  const shape = { base: 'IdOnly', fields: [], extended: [], bodyType: null, mime: false, summary };
  if (!element) return { ...shape, base: 'AllProperties' };
  shape.base = element.value('BaseShape') || 'IdOnly';
  shape.bodyType = element.value('BodyType') || null;
  shape.mime = element.value('IncludeMimeContent') === 'true';
  const more = element.get('AdditionalProperties');
  for (const property of more ? more.children : []) {
    if (property.name === 'ExtendedFieldURI') shape.extended.push(property.attrs);
    else if (property.attrs.FieldURI === 'item:MimeContent') shape.mime = true;
    else shape.fields.push(property.attrs.FieldURI);
  }
  return shape;
}

const DEFAULTS = {
  messages: ['item:Subject', 'item:Sensitivity', 'item:DateTimeSent', 'item:DateTimeCreated', 'item:Size', 'item:HasAttachments', 'item:Importance', 'message:From', 'message:IsRead'],
  events: ['item:Subject', 'item:HasAttachments', 'calendar:Start', 'calendar:End', 'calendar:LegacyFreeBusyStatus', 'calendar:Location', 'calendar:Organizer'],
  contacts: ['contacts:FileAs', 'contacts:DisplayName', 'contacts:CompanyName', 'contacts:EmailAddresses', 'contacts:PhoneNumbers'],
  tasks: ['item:Subject', 'task:DueDate', 'task:Status'],
  groups: ['contacts:DisplayName', 'contacts:FileAs'],
};

/** The fields of a shape that this kind of item has. */
function chosen(shape, kind) {
  const table = FIELDS[kind];
  const names = [...shape.fields];
  if (shape.base === 'AllProperties') {
    names.push(...Object.keys(table).filter((uri) => !table[uri].lazy && !(shape.summary && table[uri].whole)));
  } else if (shape.base === 'Default') names.push(...DEFAULTS[kind]);
  return [...new Set(names)].filter((uri) => table[uri]);
}

/** The MAPI ids that a shape reads. */
const idsOf = (shape, kind) => [...new Set([...chosen(shape, kind).flatMap((uri) => FIELDS[kind][uri].ids), ...shape.extended.map(mapi.graphId)])];

/** {$select, $expand} for a shape; `more` adds properties a filter or an operation reads. */
function selection(shape, kind, { select = [], ids = [] } = {}) {
  const uris = chosen(shape, kind);
  const table = FIELDS[kind];
  const properties = new Set(['id', 'changeKey', ...select]);
  const mapiIds = [...ids, ...shape.extended.map(mapi.graphId)];
  for (const uri of uris) {
    table[uri].select.forEach((p) => properties.add(p));
    mapiIds.push(...table[uri].ids);
  }
  if (shape.fields.includes('item:TextBody')) properties.add(kind === 'contacts' ? 'personalNotes' : 'body');
  if (kind === 'messages' && uris.length) mapiIds.push(CLASS);
  if (kind === 'tasks') { // To Do answers 400 to $select, and to properties of many values
    const list = mapiIds.find((id) => mapi.isArray(id.split(' ')[0]));
    if (list) throw unsupported(`Microsoft Graph has no properties of many values on tasks (${list}).`);
    return { $expand: mapi.expand([...new Set(mapiIds)]) };
  }
  return { $select: [...properties].join(','), $expand: mapi.expand([...new Set(mapiIds)]) };
}

/** One item as XML. `context` has zone, series, textBody, mime and event (a meeting message's event). */
function render(g, kind, shape, context = {}) {
  const uris = chosen(shape, kind);
  const table = FIELDS[kind];
  const at = { ...context, kind };
  let inner = context.mime !== undefined ? text('t:MimeContent', context.mime, { CharacterSet: 'UTF-8' }) : '';
  inner += itemId(g, kind);
  for (const uri of uris) inner += table[uri].xml(g, at);
  if (shape.fields.includes('item:TextBody')) {
    const source = kind === 'groups' ? g.notes : kind === 'contacts' ? g.personalNotes : context.textBody !== undefined ? context.textBody : g.body && g.body.content;
    inner += tag('t:TextBody', { BodyType: 'Text' }, source ? escape(source) : '');
  }
  for (const attrs of shape.extended) {
    const value = mapi.read(g, mapi.graphId(attrs));
    if (value !== undefined) inner += mapi.render(attrs, value);
  }
  if (context.meeting) inner += meetingFields(g, context.meeting, at);
  return tag(ELEMENTS[kind](g), null, inner);
}

const FROM_EVENT = ['calendar:Start', 'calendar:End', 'calendar:Location', 'calendar:Organizer', 'calendar:RequiredAttendees',
  'calendar:OptionalAttendees', 'calendar:Resources', 'calendar:UID', 'calendar:IsAllDayEvent', 'calendar:Recurrence',
  'calendar:IsCancelled', 'calendar:IsRecurring', 'calendar:CalendarItemType', 'calendar:MyResponseType', 'calendar:Duration'];
const ANSWERS = { Pos: 'Accept', Neg: 'Decline', Tent: 'Tentative' };

const REQUESTS = { principalWantsCopy: 'PrincipalWantsCopy', newMeetingRequest: 'NewMeetingRequest', fullUpdate: 'FullUpdate', informationalUpdate: 'InformationalUpdate', silentUpdate: 'SilentUpdate', outdated: 'Outdated', none: 'None' };

/** What a meeting message says about its meeting. `whole` is the message with its event, which is
 * missing when the meeting is no longer in the calendar: then the message's own times are given. */
function meetingFields(g, whole, context) {
  const known = whole.event && whole.event.id ? whole.event : null;
  const row = known || { start: whole.startDateTime, end: whole.endDateTime, isAllDay: whole.isAllDay, location: whole.location, recurrence: whole.recurrence, type: whole.type, organizer: whole.from };
  let inner = known ? itemId(known, 'events', 't:AssociatedCalendarItemId') : '';
  inner += text('t:IsDelegated', bool(whole.isDelegated)) + text('t:IsOutOfDate', bool(whole.isOutOfDate)) + text('t:HasBeenProcessed', Boolean(known));
  const answer = /Resp\.(Pos|Neg|Tent)/i.exec(itemClass(g));
  if (answer) inner += text('t:ResponseType', ANSWERS[upper(answer[1].toLowerCase())]);
  if (/Meeting\.Request/i.test(itemClass(g))) inner += text('t:MeetingRequestType', REQUESTS[whole.meetingRequestType]) + text('t:IntendedFreeBusyStatus', BUSY[row.showAs]) + text('t:IsResponseRequested', bool(whole.responseRequested));
  const { proposedNewTime: proposed } = whole;
  if (proposed && proposed.start && proposed.end) inner += text('t:ProposedStart', time.iso(time.fromGraph(proposed.start))) + text('t:ProposedEnd', time.iso(time.fromGraph(proposed.end)));
  for (const uri of known ? FROM_EVENT : ['calendar:Start', 'calendar:End', 'calendar:Location', 'calendar:Organizer', 'calendar:IsAllDayEvent', 'calendar:Recurrence', 'calendar:CalendarItemType']) {
    if (known || uri !== 'calendar:Start' || row.start) inner += event[uri].xml(row, context);
  }
  return inner;
}

module.exports = {
  REMINDER, PHONES, PICTURE, hasPicture, FILE_UNDER, FILE_AS, POSTAL, POSTALS, MILEAGE, WEDDING, COMPANIES, CONFERENCE, NETSHOW, WORKSPACE,
  FIELDS, BUSY, STATUSES, PLACES, PLACE_PARTS, CONTACT_TEXT, SENSITIVITIES, SENSITIVITY, CLASS,
  readShape, chosen, idsOf, selection, render, itemId, changeKey, mailbox, attachment, eventTime, address, date, names, memberBox,
};
