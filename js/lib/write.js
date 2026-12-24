'use strict';
// EWS's item XML as Graph's JSON, for new items and for changes.
const { EwsError, unsupported } = require('./errors');
const mapi = require('./mapi');
const time = require('./time');
const recurrence = require('./recurrence');
const { PLACES, PLACE_PARTS, CONTACT_TEXT, SENSITIVITIES, SENSITIVITY, CLASS, BUSY, STATUSES, REMINDER, PHONES, FILE_UNDER, FILE_AS, POSTAL, POSTALS, MILEAGE, WEDDING, COMPANIES, CONFERENCE, NETSHOW, WORKSPACE } = require('./render');

const lower = (s) => (s ? s[0].toLowerCase() + s.slice(1) : s);
const invert = (map) => Object.fromEntries(Object.entries(map).map(([k, v]) => [v, k]));
const flag = (e) => /^(true|1)$/i.test(e.text);

const person = (box) => {
  const email = box.value('EmailAddress');
  if (!email) throw new EwsError('ErrorInvalidRecipients', `The recipient "${box.value('Name') || ''}" has no e-mail address.`);
  return { emailAddress: { address: email, ...(box.value('Name') ? { name: box.value('Name') } : {}) } };
};
const people = (e) => e.all('Mailbox').map(person);
const body = (e) => ({ contentType: e.attrs.BodyType === 'Text' ? 'text' : 'html', content: e.text });
const strings = (e) => e.all('String').map((s) => s.text);
const utc = (e, ctx) => ({ dateTime: time.iso(time.parseDate(e.text, ctx.zone)).replace(/Z$/, ''), timeZone: 'UTC' });

/** A value that Graph keeps only as Exchange's own (MAPI) property. */
const own = (id, as = (e) => e.text) => (e, b, ctx) => { mapi.add(b, 'singleValueExtendedProperties', { id, value: String(as(e, ctx)) }); };
const instant = (e, ctx) => time.iso(time.parseDate(e.text, ctx.zone));

/** Writers: element name -> (element, body, context). An element with none is refused, so nothing a
 * program sets is lost in silence. `null` ones are the server's own and are passed over. */
const item = {
  Subject: (e, b) => { b.subject = e.text; },
  Body: (e, b) => { b.body = body(e); },
  Categories: (e, b) => { b.categories = strings(e); },
  Importance: (e, b) => { b.importance = lower(e.text); },
  ExtendedProperty: (e, b) => { mapi.add(b, ...mapi.write(e)); },
  Attachments: (e, b, ctx) => { ctx.attachments = e.children; },
  ItemId: null, ParentFolderId: null, Size: null, DateTimeReceived: null, DateTimeSent: null, DateTimeCreated: null, LastModifiedTime: null,
  DisplayTo: null, DisplayCc: null, HasAttachments: null, IsDraft: null, Culture: null, IsSubmitted: null, IsFromMe: null, IsUnmodified: null,
};

const FLAGS = { NotFlagged: 'notFlagged', Flagged: 'flagged', Complete: 'complete' };

const messages = {
  ...item,
  MimeContent: (e, b, ctx) => { ctx.mime = e.text; },
  ItemClass: (e, b) => { if (e.text && e.text !== 'IPM.Note') mapi.add(b, 'singleValueExtendedProperties', { id: CLASS, value: e.text }); },
  Sensitivity: (e, b) => { mapi.add(b, 'singleValueExtendedProperties', { id: SENSITIVITY, value: String(Math.max(0, SENSITIVITIES.indexOf(e.text))) }); },
  InReplyTo: (e, b) => { mapi.add(b, 'singleValueExtendedProperties', { id: 'String 0x1042', value: e.text }); },
  References: (e, b) => { mapi.add(b, 'singleValueExtendedProperties', { id: 'String 0x1039', value: e.text }); },
  InternetMessageHeaders: (e, b) => { b.internetMessageHeaders = e.children.map((h) => ({ name: h.attrs.HeaderName, value: h.text })); },
  From: (e, b) => { b.from = person(e.get('Mailbox')); },
  Sender: (e, b) => { b.sender = person(e.get('Mailbox')); },
  ToRecipients: (e, b) => { b.toRecipients = people(e); },
  CcRecipients: (e, b) => { b.ccRecipients = people(e); },
  BccRecipients: (e, b) => { b.bccRecipients = people(e); },
  ReplyTo: (e, b) => { b.replyTo = people(e); },
  IsRead: (e, b) => { b.isRead = flag(e); },
  IsReadReceiptRequested: (e, b) => { b.isReadReceiptRequested = flag(e); },
  IsDeliveryReceiptRequested: (e, b) => { b.isDeliveryReceiptRequested = flag(e); },
  InternetMessageId: (e, b) => { b.internetMessageId = e.text; },
  ReminderIsSet: own(REMINDER.on, flag), ReminderMinutesBeforeStart: own(REMINDER.before),
  ReminderDueBy: (e, b, ctx) => { for (const id of [REMINDER.due, REMINDER.signal]) own(id, instant)(e, b, ctx); },
  IsResponseRequested: null, ConversationTopic: null, ConversationIndex: null, IsResend: null, ResponseObjects: null,
  Flag: (e, b, ctx) => {
    const at = (name) => (e.get(name) ? utc(e.get(name), ctx) : undefined);
    b.flag = { flagStatus: FLAGS[e.value('FlagStatus')] || 'notFlagged' };
    if (at('StartDate')) b.flag.startDateTime = at('StartDate');
    if (at('DueDate')) b.flag.dueDateTime = at('DueDate');
    if (at('CompleteDate')) b.flag.completedDateTime = at('CompleteDate');
  },
};

const itemClass = (own) => (e) => {
  if (e.text && e.text.toLowerCase() !== own.toLowerCase()) throw unsupported(`Microsoft Graph gives this item the class ${own}; "${e.text}" cannot be set.`, 'an extended property of your own.');
};
const attendees = (type) => (e, b, ctx) => {
  ctx.attendees = ctx.attendees || {};
  ctx.attendees[type] = e.all('Attendee').map((a) => ({ ...person(a.get('Mailbox')), type }));
};
const SHOW = invert(BUSY);

const events = {
  ...item,
  ItemClass: itemClass('IPM.Appointment'),
  Sensitivity: (e, b) => { b.sensitivity = lower(e.text); },
  ReminderIsSet: (e, b) => { b.isReminderOn = flag(e); },
  ReminderMinutesBeforeStart: (e, b) => { b.reminderMinutesBeforeStart = Number(e.text); },
  ReminderDueBy: null,
  Start: (e, b, ctx) => { ctx.start = e.text; },
  End: (e, b, ctx) => { ctx.end = e.text; },
  IsAllDayEvent: (e, b) => { b.isAllDay = flag(e); },
  StartTimeZone: (e, b, ctx) => { ctx.startZone = e.attrs.Id; },
  EndTimeZone: (e, b, ctx) => { ctx.endZone = e.attrs.Id; },
  MeetingTimeZone: (e, b, ctx) => { if (time.iana(e.attrs.TimeZoneName)) ctx.startZone = e.attrs.TimeZoneName; },
  LegacyFreeBusyStatus: (e, b) => { b.showAs = SHOW[e.text] || 'unknown'; },
  Location: (e, b) => { b.location = { displayName: e.text }; },
  EnhancedLocation: (e, b) => { b.location = location(e); },
  ConferenceType: own(CONFERENCE), NetShowUrl: own(NETSHOW), MeetingWorkspaceUrl: own(WORKSPACE),
  RequiredAttendees: attendees('required'),
  OptionalAttendees: attendees('optional'),
  Resources: attendees('resource'),
  Recurrence: (e, b, ctx) => { ctx.recurrence = e; },
  IsResponseRequested: (e, b) => { b.responseRequested = flag(e); },
  AllowNewTimeProposal: (e, b) => { b.allowNewTimeProposals = flag(e); },
  IsOnlineMeeting: (e, b) => { b.isOnlineMeeting = flag(e); },
  UID: () => { throw unsupported('Microsoft Graph gives every new event its own UID (iCalUId); it cannot be set.', 'save without ICalUid and keep the one read back.'); },
  Duration: null, When: null, TimeZone: null, Organizer: null, ResponseObjects: null,
};

function location(e) {
  const result = { displayName: e.value('DisplayName') || '' };
  const at = e.get('PostalAddress');
  if (!at) return result;
  const pick = (names, as) => Object.fromEntries(Object.entries(names).filter(([name]) => at.value(name)).map(([name, property]) => [property, as(at.value(name))]));
  const address = pick({ Street: 'street', City: 'city', State: 'state', Country: 'countryOrRegion', PostalCode: 'postalCode' }, String);
  const coordinates = pick({ Latitude: 'latitude', Longitude: 'longitude', Accuracy: 'accuracy', Altitude: 'altitude', AltitudeAccuracy: 'altitudeAccuracy' }, Number);
  if (Object.keys(address).length) result.address = address;
  if (Object.keys(coordinates).length) result.coordinates = coordinates;
  if (at.value('LocationUri')) result.locationUri = at.value('LocationUri');
  return result;
}

const BUSINESS = { BusinessPhone: 0, BusinessPhone2: 1 };
const HOME = { HomePhone: 0, HomePhone2: 1 };

const contacts = {
  ...Object.fromEntries(Object.entries(CONTACT_TEXT).map(([name, property]) => [name, (e, b) => { b[property] = e.text; }])),
  Categories: item.Categories,
  ExtendedProperty: item.ExtendedProperty,
  Body: (e, b) => { b.personalNotes = e.attrs.BodyType === 'Text' ? e.text : toText(e.text); },
  Subject: (e, b) => { if (b.displayName === undefined) b.displayName = e.text; },
  EmailAddresses: (e, b, ctx) => { ctx.emails = also(ctx.emails, e, (x) => ({ address: x.text, ...(x.attrs.Name ? { name: x.attrs.Name } : {}) })); },
  ImAddresses: (e, b, ctx) => { ctx.ims = also(ctx.ims, e, (x) => x.text); },
  PhoneNumbers: (e, b, ctx) => { ctx.phones = also(ctx.phones, e, (x) => x.text); },
  PhysicalAddresses: (e, b, ctx) => {
    ctx.places = ctx.places || {};
    for (const x of e.all('Entry')) {
      const name = PLACES[x.attrs.Key];
      const parts = Object.fromEntries(Object.entries(PLACE_PARTS).filter(([name]) => x.has(name)).map(([field, part]) => [part, x.value(field)]));
      ctx.places[name] = { ...ctx.places[name], ...parts };
    }
  },
  Children: (e, b) => { b.children = strings(e); },
  Birthday: (e, b, ctx) => { b.birthday = birthday(e, ctx); },
  ItemClass: itemClass('IPM.Contact'),
  Attachments: item.Attachments,
  FileAsMapping: (e, b, ctx) => { ctx.fileAs = e.text; own(FILE_UNDER, () => FILE_AS[e.text] || 0)(e, b, ctx); },
  PostalAddressIndex: own(POSTAL, (e) => Math.max(0, POSTALS.indexOf(e.text))),
  Mileage: own(MILEAGE), WeddingAnniversary: own(WEDDING, (e, ctx) => birthday(e, ctx)),
  Companies: (e, b) => { mapi.add(b, 'multiValueExtendedProperties', { id: COMPANIES, value: strings(e) }); },
  Sensitivity: messages.Sensitivity, Importance: own('Integer 0x0017', (e) => Math.max(0, ['Low', 'Normal', 'High'].indexOf(e.text))),
  ItemId: null, ParentFolderId: null, CompleteName: null, Culture: null, HasPicture: null, ContactSource: null,
};

// Noon, as Graph writes it: the same day in nearly every time zone.
const birthday = (e, ctx) => `${time.instantToWall(time.parseDate(e.text, ctx.zone), ctx.zone).slice(0, 10)}T11:59:00Z`;

// A change comes as one element for every address or phone: each adds to those before it.
const also = (before, e, value) => ({ ...before, ...Object.fromEntries(e.all('Entry').map((x) => [x.attrs.Key, value(x)])) });
const dayOf = (e, ctx) => ({ dateTime: `${time.instantToWall(time.parseDate(e.text, ctx.zone), ctx.zone).slice(0, 10)}T00:00:00`, timeZone: 'UTC' });
const TASK_STATUS = invert(STATUSES);

const tasks = {
  Subject: (e, b) => { b.title = e.text; },
  Body: item.Body, Categories: item.Categories, Importance: item.Importance,
  Status: (e, b) => { b.status = TASK_STATUS[e.text]; },
  PercentComplete: (e, b) => {
    const percent = Number(e.text);
    if (percent !== 0 && percent !== 100) throw unsupported('Microsoft Graph keeps no percentage of a task but 0 and 100.', 'Status = TaskStatus.InProgress.');
    if (percent) b.status = 'completed';
    else if (b.status === undefined) b.status = 'notStarted';
  },
  DueDate: (e, b, ctx) => { b.dueDateTime = dayOf(e, ctx); },
  StartDate: (e, b, ctx) => { b.startDateTime = dayOf(e, ctx); },
  CompleteDate: (e, b, ctx) => { b.completedDateTime = dayOf(e, ctx); b.status = 'completed'; },
  ReminderIsSet: (e, b) => { b.isReminderOn = flag(e); },
  ReminderDueBy: (e, b, ctx) => { b.reminderDateTime = utc(e, ctx); },
  Recurrence: (e, b, ctx) => {
    b.recurrence = recurrence.toGraph(e);
    ctx.starts = `${b.recurrence.range.startDate}T00:00:00`;
  },
  Attachments: item.Attachments,
  ItemClass: itemClass('IPM.Task'),
  ItemId: null, ParentFolderId: null, IsComplete: null, Culture: null,
};

const WRITERS = { messages, events, contacts, tasks };

/** The Graph JSON of an item's elements, and in `notes` what needs more than one property or request. */
function write(elements, kind, ctx) {
  const json = {};
  const notes = { zone: ctx.zone };
  for (const element of elements) {
    const writer = WRITERS[kind][element.name];
    if (writer === undefined) {
      throw new EwsError('ErrorInvalidPropertySet', `${element.name} cannot be set through Microsoft Graph.`);
    }
    if (writer) writer(element, json, notes);
  }
  if (notes.emails) json.emailAddresses = inOrder(notes.emails, 'EmailAddress');
  if (notes.ims) json.imAddresses = inOrder(notes.ims, 'ImAddress');
  if (notes.phones) phones(json, notes.phones);
  if (notes.places) Object.assign(json, notes.places);
  return { json, notes };
}

const inOrder = (map, name) => [1, 2, 3].map((n) => map[name + n]).filter((v) => v && (v.address === undefined || v.address));

/** The phones that are MAPI properties; an emptied one is written as an empty text. */
function morePhones(json, map) {
  for (const [key, value] of Object.entries(map)) if (PHONES[key]) mapi.add(json, 'singleValueExtendedProperties', { id: PHONES[key], value: value || '' });
}

function phones(json, map) {
  morePhones(json, map);
  json.businessPhones = Object.keys(BUSINESS).map((k) => map[k]).filter(Boolean);
  json.homePhones = Object.keys(HOME).map((k) => map[k]).filter(Boolean);
  json.mobilePhone = map.MobilePhone || null;
}

/** The name a contact is filed under, by the order that FileAsMapping asks for; undefined when it leaves the name alone. */
function fileAs(mapping, row) {
  const { surname: last = '', givenName: given = '', middleName: middle = '', companyName: company = '', generation = '', displayName = '' } = Object.fromEntries(Object.entries(row).map(([k, v]) => [k, v || '']));
  const join = (by, ...parts) => parts.filter(Boolean).join(by);
  const first = join(' ', given, middle);
  const names = { LastCommaFirst: join(', ', last, first), LastFirst: last + first, LastSpaceFirst: join(' ', last, first) };
  const all = {
    ...names, DisplayName: displayName, FirstName: given, LastName: last, Company: company, Empty: '', FirstSpaceLast: join(' ', first, last, generation),
    LastFirstMiddleSuffix: join(' ', last, first, generation), LastFirstSuffix: join(' ', last + first, generation),
  };
  for (const [name, value] of Object.entries(names)) {
    all[`${name}Company`] = join('\r\n', value, company);
    all[`Company${name}`] = join('\r\n', company, value);
  }
  return all[mapping];
}

/** An event's times: wall time in its own zone, so that a series keeps its hour across clock changes.
 * `known` is the event as it is, for a change. */
function times(json, notes, ctx, known) {
  const allDay = json.isAllDay !== undefined ? json.isAllDay : Boolean(known && known.isAllDay);
  const own = (name) => (time.iana(name) ? name : null);
  const kept = known && known.originalStartTimeZone;
  const startZone = own(notes.startZone) || own(kept) || ctx.zoneName;
  const endZone = own(notes.endZone) || startZone;
  const value = (text, zone) => {
    const instant = time.parseDate(text, ctx.zone);
    if (Number.isNaN(instant)) throw new EwsError('ErrorInvalidPropertySet', `"${text}" is not a date.`);
    if (!allDay) return { dateTime: time.instantToWall(instant, time.iana(zone)), timeZone: zone };
    return { day: time.instantToWall(instant, time.iana(own(notes.startZone)) || ctx.zone) };
  };
  if (notes.start) json.start = value(notes.start, startZone);
  if (notes.end) json.end = value(notes.end, endZone);
  const midnight = (day) => ({ dateTime: `${day}T00:00:00`, timeZone: startZone });
  const next = (day) => new Date(Date.parse(`${day}T00:00:00Z`) + 86400000).toISOString().slice(0, 10);
  if (allDay && json.start && json.start.day) {
    const first = json.start.day.slice(0, 10);
    json.start = midnight(first);
    if (json.end && json.end.day) {
      // EWS rounds the end of an all-day event up to a midnight after its start.
      const [day, clock] = json.end.day.split('T');
      json.end = midnight(clock === '00:00:00' && day > first ? day : next(day < first ? first : day));
    }
  } else if (allDay && json.end && json.end.day) {
    const [day, clock] = json.end.day.split('T');
    json.end = midnight(clock === '00:00:00' ? day : next(day));
  }
  if (notes.recurrence) json.recurrence = recurrence.toGraph(notes.recurrence, startZone);
}

/** One list of attendees out of EWS's three; a change of one keeps the other two. */
function mergeAttendees(json, notes, known) {
  if (!notes.attendees) return;
  const before = (known && known.attendees) || [];
  json.attendees = ['required', 'optional', 'resource'].flatMap((type) =>
    notes.attendees[type] || before.filter((a) => (a.type || 'required') === type).map(({ emailAddress }) => ({ emailAddress, type })));
}

/** Text of an HTML fragment, for the places where Graph takes plain text only. */
function toText(html) {
  const { decode } = require('./xml');
  return decode(html.replace(/<(style|script|head)\b[\s\S]*?<\/\1>/gi, '').replace(/\r?\n/g, ' ')
    .replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/gi, ' '))
    .replace(/[ \t]+\n/g, '\n').trim();
}

function toHtml(value) {
  const { escape } = require('./xml');
  return `<div>${escape(value).replace(/&#13;/g, '').replace(/\n/g, '<br>')}</div>`;
}

// What an element is emptied to when a program deletes the field.
const EMPTY = {
  'item:Subject': { subject: '' }, 'item:Categories': { categories: [] }, 'item:Body': { body: { contentType: 'text', content: '' } },
  'message:ToRecipients': { toRecipients: [] }, 'message:CcRecipients': { ccRecipients: [] }, 'message:BccRecipients': { bccRecipients: [] },
  'message:ReplyTo': { replyTo: [] }, 'item:Flag': { flag: { flagStatus: 'notFlagged' } },
  'calendar:Location': { location: { displayName: '' } }, 'calendar:Recurrence': { recurrence: null },
  'item:ReminderIsSet': { isReminderOn: false }, 'contacts:Birthday': { birthday: null }, 'contacts:Children': { children: [] },
  'task:DueDate': { dueDateTime: null }, 'task:StartDate': { startDateTime: null }, 'task:CompleteDate': { completedDateTime: null }, 'task:Recurrence': { recurrence: null },
};
const OWN_TEXT = { 'contacts:Mileage': MILEAGE, 'calendar:NetShowUrl': NETSHOW, 'calendar:MeetingWorkspaceUrl': WORKSPACE };
const EMPTY_ATTENDEES = { 'calendar:RequiredAttendees': 'required', 'calendar:OptionalAttendees': 'optional', 'calendar:Resources': 'resource' };

function empty(update, kind, json, notes) {
  const extended = update.get('ExtendedFieldURI');
  if (extended) {
    throw unsupported(`Microsoft Graph cannot remove an extended property (${mapi.graphId(extended.attrs)}).`, 'SetExtendedProperty with an empty value.');
  }
  const indexed = update.get('IndexedFieldURI');
  if (indexed && kind === 'contacts') {
    const { FieldURI: field, FieldIndex: index } = indexed.attrs;
    const [, list, part] = field.split(':');
    const name = { EmailAddress: 'emails', ImAddress: 'ims', PhoneNumber: 'phones' }[list];
    if (name) (notes[name] = notes[name] || {})[index] = null;
    else {
      const place = PLACES[index];
      notes.places = notes.places || {};
      notes.places[place] = { ...notes.places[place], [PLACE_PARTS[part]]: null };
    }
    return;
  }
  const uri = update.children[0].attrs.FieldURI;
  const name = uri.split(':')[1];
  if (EMPTY_ATTENDEES[uri]) (notes.attendees = notes.attendees || {})[EMPTY_ATTENDEES[uri]] = [];
  else if (kind === 'contacts' && uri === 'item:Body') json.personalNotes = '';
  else if (EMPTY[uri]) Object.assign(json, EMPTY[uri]);
  else if (kind === 'contacts' && CONTACT_TEXT[name]) json[CONTACT_TEXT[name]] = null;
  else if (OWN_TEXT[uri] && kind !== 'tasks') mapi.add(json, 'singleValueExtendedProperties', { id: OWN_TEXT[uri], value: '' });
  else throw new EwsError('ErrorInvalidPropertyDelete', `${uri} cannot be emptied through Microsoft Graph.`);
}

module.exports = { FLAGS, utc, morePhones, fileAs, write, times, mergeAttendees, empty, toText, toHtml, body, person, people, lower };
