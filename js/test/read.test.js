'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { ews: e, start, all, failure, APP, USER, token } = require('./helpers');

const who = (address, name) => ({ emailAddress: { address, name } });
const { SearchFilter: F, ItemSchema, EmailMessageSchema: M, AppointmentSchema: A, WellKnownFolderName: W } = e;

test('FindItems: pages, totals and order', async () => {
  const { graph, service } = start();
  for (let n = 0; n < 7; n += 1) graph.addMessage({ subject: `m${n}` });
  const view = new e.ItemView(3);
  view.OrderBy.Add(ItemSchema.DateTimeReceived, e.SortDirection.Ascending);
  const seen = [];
  let page;
  do {
    page = await service.FindItems(W.Inbox, view);
    seen.push(...page.Items.map((i) => i.Subject));
    view.Offset = page.NextPageOffset;
  } while (page.MoreAvailable);
  assert.deepEqual(seen, ['m0', 'm1', 'm2', 'm3', 'm4', 'm5', 'm6']);
  assert.equal(page.TotalCount, 7);
});

test('FindItems reads past the size of one Graph page', async () => {
  const { graph, service } = start();
  graph.pageLimit = 4;
  for (let n = 0; n < 10; n += 1) graph.addMessage({ subject: `m${n}` });
  const found = await service.FindItems(W.Inbox, new e.ItemView(9));
  assert.equal(found.Items.length, 9);
  assert.equal(found.MoreAvailable, true);
});

test('FindItems with every kind of filter', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'Invoice 1', from: who('ann@x.com', 'Ann'), isRead: true, hasAttachments: true, importance: 'high', categories: ['Red'], receivedDateTime: '2026-12-01T10:00:00Z' });
  graph.addMessage({ subject: "O'Brien & Co", from: who('bob@x.com', 'Bob'), receivedDateTime: '2026-12-10T10:00:00Z', toRecipients: [who('me@example.com', 'Me')] });
  graph.addMessage({ subject: 'invoice 2', from: who('ann@x.com', 'Ann'), receivedDateTime: '2026-12-20T10:00:00Z', singleValueExtendedProperties: [{ id: 'String {00020329-0000-0000-c000-000000000046} Name Tag', value: 'v1' }] });
  const find = async (filter) => (await service.FindItems(W.Inbox, filter, new e.ItemView(50))).Items.map((i) => i.Subject).sort();
  const tagged = new e.ExtendedPropertyDefinition(e.DefaultExtendedPropertySet.PublicStrings, 'Tag', e.MapiPropertyType.String);
  assert.deepEqual(await find(new F.IsEqualTo(M.IsRead, false)), ["O'Brien & Co", 'invoice 2']);
  assert.deepEqual(await find(new F.ContainsSubstring(ItemSchema.Subject, 'invoice')), ['Invoice 1', 'invoice 2']);
  assert.deepEqual(await find(new F.ContainsSubstring(ItemSchema.Subject, "O'Brien & Co")), ["O'Brien & Co"]);
  assert.deepEqual(await find(new F.IsEqualTo(ItemSchema.Subject, "O'Brien & Co")), ["O'Brien & Co"]);
  assert.deepEqual(await find(new F.IsGreaterThan(ItemSchema.DateTimeReceived, new e.DateTime('2026-12-05T00:00:00Z'))), ["O'Brien & Co", 'invoice 2']);
  assert.deepEqual(await find(new F.IsLessThanOrEqualTo(ItemSchema.DateTimeReceived, new e.DateTime('2026-12-10T10:00:00Z'))), ['Invoice 1', "O'Brien & Co"]);
  assert.deepEqual(await find(new F.IsEqualTo(ItemSchema.HasAttachments, true)), ['Invoice 1']);
  assert.deepEqual(await find(new F.IsEqualTo(ItemSchema.Categories, 'Red')), ['Invoice 1']);
  assert.deepEqual(await find(new F.IsEqualTo(tagged, 'v1')), ['invoice 2']);
  assert.deepEqual(await find(new F.Exists(tagged)), ['invoice 2']);
  assert.deepEqual(await find(new F.ContainsSubstring(ItemSchema.DisplayTo, 'Me')), ["O'Brien & Co"]);
  assert.deepEqual(await find(new F.Not(new F.ContainsSubstring(ItemSchema.Subject, 'invoice'))), ["O'Brien & Co"]);
  assert.deepEqual(await find(new F.SearchFilterCollection(e.LogicalOperator.Or, [new F.IsEqualTo(M.From, 'bob@x.com'), new F.IsEqualTo(M.IsRead, true)])), ['Invoice 1', "O'Brien & Co"]);
  const both = new F.SearchFilterCollection(e.LogicalOperator.And);
  both.Add(new F.IsEqualTo(M.From, 'ann@x.com'));
  both.Add(new F.IsEqualTo(M.IsRead, false));
  assert.deepEqual(await find(both), ['invoice 2']);
});

test('contacts are found by e-mail address, phone, IM address and place', async () => {
  const { graph, service } = start();
  const C = e.ContactSchema;
  graph.addContact({ displayName: 'Cy', emailAddresses: [{ address: 'Cy@x.com', name: 'Cy' }, { address: "o'cy@y.com" }], mobilePhone: '+45 1', homeAddress: { city: 'Aarhus' } });
  graph.addContact({ displayName: 'Ann', emailAddresses: [{ address: 'ann@x.com' }, { address: 'cy@x.com' }], imAddresses: ['ann.im'], singleValueExtendedProperties: [{ id: 'String 0x3A21', value: '77' }] });
  graph.addContact({ displayName: 'Bob' });
  const names = async (filter, view = new e.ItemView(50)) => (await service.FindItems(W.Contacts, filter, view)).Items.map((i) => i.DisplayName);
  const asked = () => graph.calls('GET', /contacts$/).at(-1).params.$filter;

  // The address in this very place, whatever its letters; Graph itself narrows the search.
  assert.deepEqual(await names(new F.IsEqualTo(C.EmailAddress1, 'cy@x.com')), ['Cy']);
  assert.equal(asked(), "emailAddresses/any(a:a/address eq 'cy@x.com')");
  assert.deepEqual(await names(new F.IsEqualTo(C.EmailAddress2, 'cy@x.com')), ['Ann']);
  assert.deepEqual(await names(new F.IsEqualTo(C.EmailAddress3, 'cy@x.com')), []);
  assert.deepEqual(await names(new F.IsEqualTo(C.EmailAddress2, "o'cy@y.com")), ['Cy']);
  const any = new F.SearchFilterCollection(e.LogicalOperator.Or, [C.EmailAddress1, C.EmailAddress2, C.EmailAddress3].map((field) => new F.IsEqualTo(field, 'cy@x.com')));
  assert.deepEqual((await names(any)).sort(), ['Ann', 'Cy']);
  assert.match(asked(), /^\(emailAddresses/);
  assert.deepEqual(await names(new F.ContainsSubstring(C.EmailAddress1, 'CY@X.com', e.ContainmentMode.FullString, e.ComparisonMode.IgnoreCase)), ['Cy']);
  assert.deepEqual(await names(new F.ContainsSubstring(C.EmailAddress1, 'cy@x.com', e.ContainmentMode.FullString, e.ComparisonMode.Exact)), []);

  // What Graph cannot decide is checked here.
  assert.deepEqual((await names(new F.ContainsSubstring(C.EmailAddress1, '@x.com'))).sort(), ['Ann', 'Cy']);
  assert.equal(asked(), undefined);
  assert.deepEqual((await names(new F.IsNotEqualTo(C.EmailAddress1, 'cy@x.com'))).sort(), ['Ann', 'Bob']);
  assert.deepEqual((await names(new F.Not(new F.IsEqualTo(C.EmailAddress1, 'cy@x.com')))).sort(), ['Ann', 'Bob']);
  assert.deepEqual((await names(new F.Exists(C.EmailAddress1))).sort(), ['Ann', 'Cy']);
  const both = new F.SearchFilterCollection(e.LogicalOperator.And, [new F.IsEqualTo(C.EmailAddress1, 'cy@x.com'), new F.IsEqualTo(C.DisplayName, 'Ann')]);
  assert.deepEqual(await names(both), []);

  assert.deepEqual(await names(new F.IsEqualTo(C.MobilePhone, '+45 1')), ['Cy']);
  assert.deepEqual(await names(new F.IsEqualTo(C.Pager, '77')), ['Ann']);
  assert.deepEqual(await names(new F.IsEqualTo(C.ImAddress1, 'ann.im')), ['Ann']);
  assert.deepEqual(await names(new F.IsEqualTo(C.HomeAddressCity, 'aarhus')), ['Cy']);

  const view = new e.ItemView(50);
  view.OrderBy.Add(C.DisplayName, e.SortDirection.Ascending);
  assert.deepEqual(await names(any, view), ['Ann', 'Cy']);
  assert.equal(graph.calls('GET', /contacts$/).at(-1).params.$orderby, undefined);
  const byAddress = new e.ItemView(50);
  byAddress.OrderBy.Add(C.EmailAddress1, e.SortDirection.Descending);
  assert.deepEqual(await names(new F.Exists(C.EmailAddress1), byAddress), ['Cy', 'Ann']);
});

test('a filter with an order Graph refuses: the sorted field goes first, or the rows are sorted here', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'x b', isRead: false, from: who('b@x.com') });
  graph.addMessage({ subject: 'x a', isRead: false, from: who('a@x.com') });
  graph.addMessage({ subject: 'x c', isRead: true, from: who('c@x.com') });
  const by = async (field) => {
    const view = new e.ItemView(10);
    view.OrderBy.Add(field, e.SortDirection.Ascending);
    return (await service.FindItems(W.Inbox, new F.IsEqualTo(M.IsRead, false), view)).Items.map((i) => i.Subject);
  };
  assert.deepEqual(await by(ItemSchema.DateTimeReceived), ['x b', 'x a']);
  assert.deepEqual(await by(ItemSchema.Subject), ['x a', 'x b']);
  assert.deepEqual(await by(M.From), ['x a', 'x b']);
});

test('FindItems with a query string and with IdOnly', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'quarterly report' });
  graph.addMessage({ subject: 'lunch' });
  const found = await service.FindItems(W.Inbox, 'subject:report', new e.ItemView(5));
  assert.equal(found.TotalCount, 1);
  const view = new e.ItemView(5);
  view.PropertySet = new e.PropertySet(e.BasePropertySet.IdOnly);
  graph.requests.length = 0;
  const [item] = (await service.FindItems(W.Inbox, view)).Items;
  assert.equal(graph.requests[0].params.$select, 'id,changeKey');
  assert.throws(() => item.Subject);
});

test('LoadPropertiesForItems, BindToItems and Load fill in what a search leaves out', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'a', body: { contentType: 'html', content: '<p>one &amp; two</p>' } });
  graph.addMessage({ subject: 'b', body: { contentType: 'html', content: '<p>two</p>' } });
  const found = await service.FindItems(W.Inbox, new e.ItemView(5));
  await service.LoadPropertiesForItems(found.Items, new e.PropertySet(e.BasePropertySet.FirstClassProperties));
  assert.deepEqual(found.Items.map((i) => i.Body.Text).sort(), ['<p>one &amp; two</p>', '<p>two</p>']);
  const bound = await service.BindToItems([found.Items[0].Id, new e.ItemId('AAA=')], new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Subject]));
  assert.equal(bound.Responses[0].Item.Subject, 'b');
  assert.equal(bound.Responses[1].Result, e.ServiceResult.Error);
  const text = new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Body]);
  text.RequestedBodyType = e.BodyType.Text;
  await found.Items[1].Load(text);
  assert.equal(found.Items[1].Body.Text.trim(), 'one &amp; two');
  assert.equal(found.Items[1].Body.BodyType, e.BodyType.Text);
});

test('EmailMessage.Bind: every property in the list', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({
    subject: 'All', body: { contentType: 'html', content: '<b>hi</b>' }, bodyPreview: 'hi', from: who('ann@x.com', 'Ann'), sender: who('sec@x.com', 'Sec'),
    toRecipients: [who('a@x.com', 'A'), who('b@x.com', 'B')], ccRecipients: [who('c@x.com', 'C')], bccRecipients: [who('d@x.com', 'D')], replyTo: [who('r@x.com', 'R')],
    categories: ['Red', 'Blue'], importance: 'high', internetMessageId: '<1@x.com>', internetMessageHeaders: [{ name: 'X-One', value: 'a <b>' }, { name: 'Received', value: 'r' }],
    singleValueExtendedProperties: [{ id: 'Integer 0x0E08', value: '1234' }, { id: 'String 0x001A', value: 'IPM.Note' }, { id: 'String 0x1042', value: '<0@x.com>' }, { id: 'String 0x1039', value: '<00@x.com>' }, { id: 'String 0x0070', value: 'All' }],
  });
  graph.attach(row, { name: 'a.txt', contentBytes: Buffer.from('hello').toString('base64') });
  const set = new e.PropertySet(e.BasePropertySet.FirstClassProperties, [ItemSchema.MimeContent, ItemSchema.TextBody]);
  const m = await e.EmailMessage.Bind(service, new e.ItemId('M/0001+x='), set);
  assert.equal(m.Subject, 'All');
  assert.equal(m.Body.Text, '<b>hi</b>');
  assert.equal(m.Body.BodyType, e.BodyType.HTML);
  assert.equal(m.TextBody.Text, 'hi');
  assert.equal(m.Preview, 'hi');
  assert.deepEqual([m.From.Name, m.From.Address, m.Sender.Address], ['Ann', 'ann@x.com', 'sec@x.com']);
  assert.deepEqual(all(m.ToRecipients).map((r) => r.Address), ['a@x.com', 'b@x.com']);
  assert.deepEqual([all(m.CcRecipients)[0].Address, all(m.BccRecipients)[0].Address, all(m.ReplyTo)[0].Address], ['c@x.com', 'd@x.com', 'r@x.com']);
  assert.equal(m.DisplayTo, 'A; B');
  assert.deepEqual([m.InternetMessageId, m.InReplyTo, m.References, m.ConversationTopic], ['<1@x.com>', '<0@x.com>', '<00@x.com>', 'All']);
  assert.deepEqual([m.Size, m.ItemClass, m.Importance, m.IsRead, m.HasAttachments, m.IsDraft], [1234, 'IPM.Note', e.Importance.High, false, true, false]);
  assert.deepEqual(m.Categories.GetEnumerator(), ['Red', 'Blue']);
  assert.equal(m.DateTimeReceived.ToISOString(), new Date(row.receivedDateTime).toISOString());
  assert.equal(m.InternetMessageHeaders.Find('X-One').Value, 'a <b>');
  assert.match(Buffer.from(m.MimeContent.Content, 'base64').toString(), /^Subject: All/);
  assert.equal(m.Attachments.Count, 1);
  assert.equal(m.ParentFolderId.UniqueId, 'F/inbox=');
  assert.equal(m.ConversationId.UniqueId, 'CONV/1+=');
});

test('extended properties are read by any spelling of their id', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ singleValueExtendedProperties: [{ id: 'Boolean 0x0E1F', value: 'true' }, { id: 'String {00062008-0000-0000-C000-000000000046} Id 0x8554', value: '16.0' }] });
  const flag = new e.ExtendedPropertyDefinition(0x0E1F, e.MapiPropertyType.Boolean);
  const version = new e.ExtendedPropertyDefinition(e.DefaultExtendedPropertySet.Common, 0x8554, e.MapiPropertyType.String);
  const none = new e.ExtendedPropertyDefinition(0x1234, e.MapiPropertyType.String);
  const item = await e.Item.Bind(service, new e.ItemId(row.id), new e.PropertySet(e.BasePropertySet.IdOnly, [flag, version, none]));
  const out = { outValue: null };
  assert.equal(item.TryGetProperty(version, out), true);
  assert.equal(out.outValue, '16.0');
  assert.equal(item.TryGetProperty(none, { outValue: null }), false);
  assert.equal(item.ExtendedProperties.Items.length, 2);
  assert.equal(item.ExtendedProperties.TryGetValue(flag, out), true);
  assert.equal(String(out.outValue), 'true');
});

test('FindAppointments shows a calendar view in the zone of the service', async () => {
  const { graph, service } = start({ zone: 'W. Europe Standard Time' });
  graph.addEvent({ subject: 'one', location: { displayName: 'Room & 1' }, type: 'occurrence', seriesMasterId: 'X', start: { dateTime: '2026-12-24T10:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-24T11:00:00.0000000', timeZone: 'UTC' } });
  graph.addEvent({ subject: 'late', start: { dateTime: '2027-01-24T10:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2027-01-24T11:00:00.0000000', timeZone: 'UTC' } });
  graph.addEvent({ subject: 'day', isAllDay: true, start: { dateTime: '2026-12-25T00:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-26T00:00:00.0000000', timeZone: 'UTC' } });
  const view = new e.CalendarView(new e.DateTime('2026-12-24T00:00:00Z'), new e.DateTime('2026-12-31T00:00:00Z'));
  const found = await service.FindAppointments(W.Calendar, view);
  assert.deepEqual(found.Items.map((i) => i.Subject), ['one', 'day']);
  const [one, day] = found.Items;
  assert.equal(one.Start.ToISOString(), '2026-12-24T10:00:00.000Z');
  assert.equal(one.Location, 'Room & 1');
  assert.equal(one.IsRecurring, true);
  assert.equal(one.AppointmentType, e.AppointmentType.Occurrence);
  assert.equal(day.IsAllDayEvent, true);
  assert.equal(day.Start.ToISOString(), '2026-12-24T23:00:00.000Z', 'midnight in Berlin');
  const calendar = await e.CalendarFolder.Bind(service, W.Calendar);
  assert.equal((await calendar.FindAppointments(view)).Items.length, 2);
});

test('Appointment.Bind: every property in the list', async () => {
  const { graph, service } = start();
  graph.addEvent({
    subject: 'Plan', body: { contentType: 'html', content: 'x' }, attendees: [
      { type: 'required', status: { response: 'accepted', time: '2026-12-01T00:00:00Z' }, emailAddress: { name: 'A', address: 'a@x.com' } },
      { type: 'optional', status: { response: 'none', time: '0001-01-01T00:00:00Z' }, emailAddress: { name: 'B', address: 'b@x.com' } },
      { type: 'resource', status: { response: 'declined' }, emailAddress: { name: 'R', address: 'r@x.com' } }],
    showAs: 'oof', isCancelled: true, iCalUId: 'UID1', originalStartTimeZone: 'Pacific Standard Time',
    recurrence: { pattern: { type: 'weekly', interval: 2, daysOfWeek: ['monday', 'friday'], firstDayOfWeek: 'monday' }, range: { type: 'numbered', startDate: '2026-12-21', numberOfOccurrences: 5, recurrenceTimeZone: 'UTC' } },
  });
  const a = await e.Appointment.Bind(service, new e.ItemId('E/0001+x='));
  assert.equal(a.Subject, 'Plan');
  assert.deepEqual([all(a.RequiredAttendees)[0].Address, all(a.OptionalAttendees)[0].Address, all(a.Resources)[0].Address], ['a@x.com', 'b@x.com', 'r@x.com']);
  assert.equal(all(a.RequiredAttendees)[0].ResponseType, e.MeetingResponseType.Accept);
  assert.deepEqual([a.LegacyFreeBusyStatus, a.IsCancelled, a.ICalUid, a.IsReminderSet, a.ReminderMinutesBeforeStart, a.IsMeeting], [e.LegacyFreeBusyStatus.OOF, true, 'UID1', true, 15, true]);
  assert.equal(a.Organizer.Address, 'me@example.com');
  assert.equal(a.End.ToISOString(), '2026-12-24T11:00:00.000Z');
  assert.equal(a.Duration.TotalMinutes, 60);
  assert.equal(a.Recurrence.constructor.name, 'WeeklyPattern');
  assert.equal(Number(a.Recurrence.Interval), 2);
  assert.equal(Number(a.Recurrence.NumberOfOccurrences), 5);
  assert.equal(a.MyResponseType, e.MeetingResponseType.Organizer);
});

function minutes(date) { return (Date.parse(date) - Date.UTC(1601, 0, 1)) / 60000; }
function blob({ first, last, deleted, modified, startOffset, exceptions }) {
  const parts = [];
  const u16 = (v) => { const b = Buffer.alloc(2); b.writeUInt16LE(v); parts.push(b); };
  const u32 = (v) => { const b = Buffer.alloc(4); b.writeUInt32LE(v); parts.push(b); };
  u16(0x3004); u16(0x3004); u16(0x200a); u16(0); u16(0); u32(0); u32(1440); u32(0);
  u32(0x2022); u32(10); u32(0);
  u32(deleted.length); deleted.forEach(u32);
  u32(modified.length); modified.forEach(u32);
  u32(first); u32(last); u32(0x3006); u32(0x3009); u32(startOffset); u32(startOffset + 60);
  u16(exceptions.length);
  for (const start of exceptions) { u32(start); u32(start + 60); u32(start); u16(0); }
  return Buffer.concat(parts).toString('base64');
}

test('a series: its first, last, changed and deleted occurrences, and binding by index', async () => {
  const { graph, service } = start();
  const days = [1, 2, 3, 4, 5].map((d) => `2026-12-0${d}`);
  const master = graph.addEvent({
    subject: 'daily', type: 'seriesMaster', recurrence: { pattern: { type: 'daily', interval: 1 }, range: { type: 'numbered', startDate: days[0], numberOfOccurrences: 5, recurrenceTimeZone: 'UTC' } },
    singleValueExtendedProperties: [{
      id: 'Binary {00062002-0000-0000-c000-000000000046} Id 0x8216',
      value: blob({ first: minutes(days[0]), last: minutes(days[4]), startOffset: 600, deleted: [minutes(days[1]), minutes(days[3])], modified: [minutes(days[3])], exceptions: [minutes(days[3]) + 600] }),
    }],
  });
  const child = (day, hour, type) => graph.addEvent({ subject: `daily ${day}`, type, seriesMasterId: master.id, originalStart: `${day}T10:00:00Z`, start: { dateTime: `${day}T${hour}:00:00.0000000`, timeZone: 'UTC' }, end: { dateTime: `${day}T${hour + 1}:00:00.0000000`, timeZone: 'UTC' } });
  child(days[0], 10, 'occurrence');
  child(days[2], 10, 'occurrence');
  child(days[3], 15, 'exception');
  child(days[4], 10, 'occurrence');
  const a = await e.Appointment.Bind(service, new e.ItemId(master.id));
  assert.equal(a.FirstOccurrence.Start.ToISOString(), '2026-12-01T10:00:00.000Z');
  assert.equal(a.LastOccurrence.Start.ToISOString(), '2026-12-05T10:00:00.000Z');
  assert.deepEqual(all(a.ModifiedOccurrences).map((o) => o.Start.ToISOString()), ['2026-12-04T15:00:00.000Z']);
  assert.deepEqual(all(a.DeletedOccurrences).map((o) => o.OriginalStart.ToISOString()), ['2026-12-02T10:00:00.000Z']);
  const { MimeContent } = await e.Appointment.Bind(service, a.Id, new e.PropertySet(e.BasePropertySet.IdOnly, e.ItemSchema.MimeContent));
  const lines = Buffer.from(MimeContent.Content || MimeContent.content, 'base64').toString().split('\r\n');
  assert.deepEqual(lines.filter((l) => /^(BEGIN:VEVENT|DTSTART|RRULE|EXDATE|RECURRENCE-ID|UID)/.test(l)), [
    'BEGIN:VEVENT', 'UID:' + lines.find((l) => l.startsWith('UID')).slice(4), 'DTSTART:20261224T100000Z', 'RRULE:FREQ=DAILY;COUNT=5', 'EXDATE:20261202T100000Z',
    'BEGIN:VEVENT', 'UID:' + lines.find((l) => l.startsWith('UID')).slice(4), 'DTSTART:20261204T150000Z', 'RECURRENCE-ID:20261204T100000Z',
  ]);
  const third = await e.Appointment.BindToOccurrence(service, a.Id, 3);
  assert.equal(third.Subject, `daily ${days[2]}`);
  assert.equal((await failure(() => e.Appointment.BindToOccurrence(service, a.Id, 2))).code, 'ErrorCalendarOccurrenceIsDeletedFromRecurrence');
  assert.equal((await failure(() => e.Appointment.BindToOccurrence(service, a.Id, 9))).code, 'ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange');
  const back = await e.Appointment.BindToRecurringMaster(service, third.Id);
  assert.equal(back.Id.UniqueId, a.Id.UniqueId);
});

test('folders: Bind, FindFolders shallow, deep and filtered', async () => {
  const { graph, service } = start();
  const inbox = graph.folder('inbox');
  const child = graph.addFolder({ displayName: 'Projects', parentFolderId: inbox.id });
  graph.addFolder({ displayName: 'Deep', parentFolderId: child.id });
  graph.addMessage({});
  const f = await e.Folder.Bind(service, W.Inbox);
  assert.deepEqual([f.DisplayName, f.TotalCount, f.UnreadCount, f.ChildFolderCount, f.FolderClass], ['Inbox', 1, 1, 1, 'IPF.Note']);
  const names = (r) => r.Folders.map((x) => x.DisplayName);
  assert.deepEqual(names(await service.FindFolders(W.Inbox, new e.FolderView(10))), ['Projects']);
  const deep = new e.FolderView(100);
  deep.Traversal = e.FolderTraversal.Deep;
  assert.deepEqual(names(await service.FindFolders(f.Id, deep)), ['Projects', 'Deep']);
  const top = await service.FindFolders(W.MsgFolderRoot, deep);
  assert.ok(names(top).includes('Calendar') && names(top).includes('Contacts') && names(top).includes('Deep'));
  assert.equal(top.Folders.find((x) => x.DisplayName === 'Calendar').constructor.name, 'CalendarFolder');
  assert.deepEqual(names(await service.FindFolders(W.MsgFolderRoot, new F.IsEqualTo(e.FolderSchema.DisplayName, 'Projects'), deep)), ['Projects']);
  assert.equal((await failure(() => e.Folder.Bind(service, new e.FolderId('nope')))).code, 'ErrorFolderNotFound');
  assert.equal((await e.Folder.Bind(service, W.SentItems)).DisplayName, 'Sent Items');
  assert.equal((await e.ContactsFolder.Bind(service, W.Contacts)).DisplayName, 'Contacts');
  assert.equal((await e.TasksFolder.Bind(service, W.Tasks)).DisplayName, 'Tasks');
  assert.equal((await f.FindItems(new e.ItemView(5))).Items.length, 1);
});

test('contacts: found and read with addresses, phones and company', async () => {
  const { graph, service } = start();
  graph.addContact({ displayName: 'Ann Lee', givenName: 'Ann', surname: 'Lee', companyName: 'X & Y', emailAddresses: [{ address: 'ann@x.com', name: 'Ann' }, { address: 'ann2@x.com' }], businessPhones: ['1'], mobilePhone: '2', homeAddress: { city: 'Yerevan' }, birthday: '1990-02-03T11:59:00Z', personalNotes: 'n' });
  const { Items: [c] } = await service.FindItems(W.Contacts, new F.IsEqualTo(e.ContactSchema.Surname, 'Lee'), new e.ItemView(5));
  await c.Load();
  assert.deepEqual([c.DisplayName, c.GivenName, c.Surname, c.CompanyName], ['Ann Lee', 'Ann', 'Lee', 'X & Y']);
  assert.equal(c.EmailAddresses._getItem(e.EmailAddressKey.EmailAddress1).Address, 'ann@x.com');
  assert.equal(c.EmailAddresses._getItem(e.EmailAddressKey.EmailAddress2).Address, 'ann2@x.com');
  assert.equal(c.PhoneNumbers._getItem(e.PhoneNumberKey.MobilePhone), '2');
  assert.equal(c.PhysicalAddresses._getItem(e.PhysicalAddressKey.Home).City, 'Yerevan');
  assert.equal(c.CompleteName.GivenName, 'Ann');
  const again = await e.Contact.Bind(service, c.Id);
  assert.equal(again.Body.Text, 'n');
});

test('meeting messages have their own classes and lead to the calendar item', async () => {
  const { graph, service } = start();
  const event = graph.addEvent({ subject: 'Meet', isOrganizer: false });
  graph.addMessage({ '@odata.type': '#microsoft.graph.eventMessageRequest', subject: 'Meet', eventId: event.id });
  graph.addMessage({ '@odata.type': '#microsoft.graph.eventMessageResponse', subject: 'Accepted: Meet', eventId: event.id, singleValueExtendedProperties: [{ id: 'String 0x001A', value: 'IPM.Schedule.Meeting.Resp.Pos' }] });
  const { Items } = await service.FindItems(W.Inbox, new e.ItemView(5));
  assert.deepEqual(Items.map((i) => i.constructor.name), ['MeetingResponse', 'MeetingRequest']);
  const request = await e.MeetingMessage.Bind(service, Items[1].Id);
  assert.equal(request.AssociatedAppointmentId.UniqueId, 'E/0001+x=');
  const whole = await e.MeetingRequest.Bind(service, Items[1].Id);
  assert.equal(whole.Start.ToISOString(), '2026-12-24T10:00:00.000Z');
});

test('FindConversation and GetConversationItems', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'Topic', conversationId: 'C-1_', from: who('a@x.com', 'A'), isRead: true });
  graph.addMessage({ subject: 'Other', conversationId: 'C-2_', from: who('b@x.com', 'B') });
  graph.addMessage({ subject: 'RE: Topic', conversationId: 'C-1_', from: who('b@x.com', 'B'), hasAttachments: true });
  const found = await service.FindConversation(new e.ConversationIndexedItemView(10), new e.FolderId(W.Inbox));
  const list = found.Conversations || found;
  assert.equal(list.length, 2);
  const [first] = list;
  assert.deepEqual([first.Topic, first.MessageCount, first.UnreadCount, first.HasAttachments, first.Id.UniqueId], ['Topic', 2, 1, true, 'C/1+']);
  const whole = await service.GetConversationItems(first.Id, new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Subject]), null, null, e.ConversationSortOrder.DateOrderAscending);
  const nodes = all(whole.ConversationNodes || whole.Conversation.ConversationNodes);
  assert.deepEqual(nodes.map((n) => n.Items[0].Subject), ['Topic', 'RE: Topic']);
});

test('whose mailbox: /me, impersonation, a shared folder, an application without a mailbox', async () => {
  const { graph, service } = start();
  await e.Folder.Bind(service, W.Inbox);
  assert.match(graph.requests.at(-1).path, /^\/me\//);
  await e.Folder.Bind(service, new e.FolderId(W.Inbox, new e.Mailbox('shared@x.com')));
  assert.match(graph.requests.at(-1).path, /^\/users\/shared@x.com\//);
  service.ImpersonatedUserId = new e.ImpersonatedUserId(e.ConnectingIdType.SmtpAddress, 'ann@x.com');
  await e.Folder.Bind(service, W.Inbox);
  assert.match(graph.requests.at(-1).path, /^\/users\/ann@x.com\//);
  const app = start({ credentials: new e.OAuthCredentials(APP) });
  const error = await failure(() => e.Folder.Bind(app.service, W.Inbox));
  assert.equal(error.code, 'ErrorAccessDenied');
  assert.match(error.message, /ImpersonatedUserId/);
  app.service.GraphSettings.mailbox = 'one@x.com';
  await e.Folder.Bind(app.service, W.Inbox);
  assert.match(app.graph.requests.at(-1).path, /^\/users\/one@x.com\//);
});

test('an item found in a shared mailbox is read from that mailbox', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 's' });
  const { Items: [item] } = await service.FindItems(new e.FolderId(W.Inbox, new e.Mailbox('shared@x.com')), new e.ItemView(1));
  await item.Load();
  assert.match(graph.requests.at(-1).path, /^\/users\/shared@x.com\/messages\//);
});

test('sign-in: secrets, getToken, @azure/identity objects, and clear words for what cannot work', async () => {
  const { graph, service } = start();
  let asked;
  service.Credentials = { getToken: async (scope) => { asked = scope; return { token: USER, expiresOnTimestamp: 1 }; } };
  await e.Folder.Bind(service, W.Inbox);
  assert.equal(asked, 'https://graph.microsoft.com/.default');
  assert.equal(graph.requests.at(-1).headers.authorization, `Bearer ${USER}`);
  service.Credentials = new e.WebCredentials('user', 'secret');
  assert.match((await failure(() => e.Folder.Bind(service, W.Inbox))).message, /user name and password/);
  service.Credentials = new e.OAuthCredentials(token({ aud: 'https://outlook.office365.com', scp: 'EWS.AccessAsUser.All' }));
  assert.match((await failure(() => e.Folder.Bind(service, W.Inbox))).message, /for Exchange/);
  const credentials = new e.GraphCredentials({ tenantId: 't', clientId: 'c', clientSecret: 'top-secret' });
  assert.ok(!require('node:util').inspect(credentials, { depth: 5 }).includes('top-secret'));
  assert.ok(!JSON.stringify(credentials).includes('top-secret'));
  assert.throws(() => new e.GraphCredentials({ tenantId: 't' }), /needs/);
});

test('failures: throttling is waited out, a refusal names the permission, a broken answer stays an error', async () => {
  const { graph, service } = start();
  graph.fail(/GET .*inbox$/, 429, 'TooManyRequests', { times: 2, headers: { 'retry-after': '1' } });
  assert.equal((await e.Folder.Bind(service, W.Inbox)).DisplayName, 'Inbox');
  graph.fail(/GET .*inbox$/, 429, 'TooManyRequests', { times: 50 });
  assert.equal((await failure(() => e.Folder.Bind(service, W.Inbox))).code, 'ErrorServerBusy');
  graph.failures = [];
  graph.fail(/GET .*messages$/, 403, 'ErrorAccessDenied', { message: 'Access is denied.' });
  const denied = await failure(() => service.FindItems(W.Inbox, new e.ItemView(1)));
  assert.equal(denied.code, 'ErrorAccessDenied');
  assert.match(denied.message, /Mail\.Read\b/);
  graph.fail(/GET .*inbox$/, 0, '', { times: 1 });
  assert.equal((await e.Folder.Bind(service, W.Inbox)).DisplayName, 'Inbox');
});

test('what Graph does not have is refused in words, not skipped', async () => {
  const { service } = start();
  const standing = await service.EnableAlwaysCategorizeItemsInConversations([new e.ConversationId('CONV=')], ['Red'], false);
  assert.match(standing.Responses[0].ErrorMessage, /standing actions/);
  const archive = await failure(() => e.Folder.Bind(service, W.ArchiveRoot));
  assert.match(archive.message, /In-Place Archive/);
  const uid = await failure(() => service.FindItems(W.Inbox, new F.IsEqualTo(A.Location, 'x'), new e.ItemView(1)));
  assert.equal(uid.code, 'ErrorUnsupportedPathForQuery');
});
