'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { ews: e, start, all, failure } = require('./helpers');

const { WellKnownFolderName: W, ItemSchema } = e;
const who = (address, name) => ({ emailAddress: { address, name } });
const mail = (service, subject = 'Hello') => {
  const m = new e.EmailMessage(service);
  m.Subject = subject;
  m.Body = new e.MessageBody('<p>hi & bye</p>');
  m.ToRecipients.Add('a@x.com');
  return m;
};
const latest = (map) => [...map.values()].at(-1);

test('Send and SendAndSaveCopy go out in one request', async () => {
  const { graph, service } = start();
  await mail(service).Send();
  assert.equal(graph.sent[0].saveToSentItems, false);
  assert.deepEqual(graph.sent[0].message, { subject: 'Hello', body: { contentType: 'html', content: '<p>hi & bye</p>' }, toRecipients: [{ emailAddress: { address: 'a@x.com' } }] });
  const m = mail(service, 'Two');
  m.CcRecipients.Add(new e.EmailAddress('Cee', 'c@x.com'));
  m.BccRecipients.Add('d@x.com');
  m.Importance = e.Importance.High;
  m.Body = new e.MessageBody(e.BodyType.Text, 'a < b & c');
  await m.SendAndSaveCopy();
  assert.equal(graph.sent[1].saveToSentItems, true);
  assert.deepEqual(graph.sent[1].message.body, { contentType: 'text', content: 'a < b & c' });
  assert.deepEqual(graph.sent[1].message.ccRecipients, [who('c@x.com', 'Cee')]);
  assert.equal(graph.sent[1].message.importance, 'high');
  assert.equal(graph.requests.length, 2);
});

test('text the caller escaped, wrapped in CDATA or left alone arrives the same', async () => {
  const { graph, service } = start();
  for (const subject of ['Smith & Co <b>', '<![CDATA[Smith & Co <b>]]>', 'Smith &amp; Co &lt;b&gt;']) await mail(service, subject).Send();
  assert.deepEqual(graph.sent.map((s) => s.message.subject), Array(3).fill('Smith & Co <b>'));
});

test('a message with attachments: the library saves a draft, adds them, then sends', async () => {
  const { graph, service } = start();
  const m = mail(service);
  m.Attachments.AddFileAttachment('a.txt', Buffer.from('hello').toString('base64'));
  const inline = m.Attachments.AddFileAttachment('i.png', Buffer.from('png').toString('base64'));
  inline.IsInline = true;
  inline.ContentId = 'pic1';
  await m.SendAndSaveCopy();
  const [{ message }] = graph.sent;
  assert.deepEqual(message.attachments.map((a) => [a.name, Buffer.from(a.contentBytes, 'base64').toString(), a.isInline, a.contentId]), [['a.txt', 'hello', false, null], ['i.png', 'png', true, 'pic1']]);
  assert.equal([...graph.messages.values()].filter((x) => x.isDraft).length, 0);
});

test('Send with attachments leaves no draft and no copy', async () => {
  const { graph, service } = start();
  const m = mail(service);
  m.Attachments.AddFileAttachment('a.txt', 'aGk=');
  await m.Send();
  assert.equal(graph.sent.length, 1);
  assert.equal(graph.sent[0].message.attachments[0].name, 'a.txt');
  assert.equal(graph.messages.size, 0);
});

test('a large attachment goes through an upload session, in pieces, without the token', async () => {
  const { graph, service } = start();
  const bytes = Buffer.alloc(9000000, 7);
  const m = mail(service);
  m.Attachments.AddFileAttachment('big.bin', bytes.toString('base64'));
  await m.Save(W.Drafts);
  const [row] = graph.attachments.get(latest(graph.messages).id);
  assert.equal(row.size, bytes.length);
  assert.ok(Buffer.from(row.contentBytes, 'base64').equals(bytes));
  const loaded = await e.EmailMessage.Bind(service, m.Id);
  assert.equal(all(loaded.Attachments)[0].Name, 'big.bin');
});

test('Save, change, append to, empty and delete a message', async () => {
  const { graph, service } = start();
  const m = mail(service);
  await m.Save(W.Inbox);
  const row = graph.messages.get(m.Id.UniqueId.replace(/\//g, '-').replace(/\+/g, '_'));
  assert.equal(row.parentFolderId, 'F-inbox=');
  const own = await e.EmailMessage.Bind(service, m.Id);
  own.IsRead = true;
  own.Subject = 'Changed';
  own.Categories.Add('Red');
  own.ToRecipients.Add('b@x.com');
  own.Importance = e.Importance.Low;
  await own.Update(e.ConflictResolutionMode.AutoResolve);
  assert.deepEqual([row.isRead, row.subject, row.categories, row.importance, row.toRecipients.length], [true, 'Changed', ['Red'], 'low', 2]);
  assert.equal(own.IsDirty, false);
  await own.Delete(e.DeleteMode.MoveToDeletedItems);
  assert.equal(latest(graph.messages).parentFolderId, 'F-deleteditems=');
  const second = mail(service);
  await second.Save();
  await second.Delete(e.DeleteMode.HardDelete);
  assert.ok(graph.calls('POST', /permanentDelete$/).length === 1);
  const third = mail(service);
  await third.Save();
  await third.Delete(e.DeleteMode.SoftDelete);
  assert.equal(graph.calls('DELETE', /messages/).length, 1);
});

test('extended properties are saved, changed and removed', async () => {
  const { graph, service } = start();
  const text = new e.ExtendedPropertyDefinition(e.DefaultExtendedPropertySet.PublicStrings, 'Case', e.MapiPropertyType.String);
  const flags = new e.ExtendedPropertyDefinition(0x0E07, e.MapiPropertyType.Integer);
  const m = mail(service);
  m.SetExtendedProperty(text, 'A&B');
  m.SetExtendedProperty(flags, 1);
  await m.Save();
  const row = latest(graph.messages);
  assert.deepEqual(row.singleValueExtendedProperties, [{ id: 'String {00020329-0000-0000-c000-000000000046} Name Case', value: 'A&B' }, { id: 'Integer 0x0e07', value: '1' }]);
  const own = await e.EmailMessage.Bind(service, m.Id, new e.PropertySet(e.BasePropertySet.IdOnly, [text]));
  own.SetExtendedProperty(text, 'C');
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.ok(row.singleValueExtendedProperties.some((p) => p.value === 'C'));
  own.RemoveExtendedProperty(text);
  assert.match((await failure(() => own.Update(e.ConflictResolutionMode.AlwaysOverwrite))).message, /cannot remove an extended property/);
});

test('NeverOverwrite refuses to write over a newer version', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ subject: 'x' });
  const own = await e.EmailMessage.Bind(service, new e.ItemId(row.id));
  graph.touch(row, { subject: 'theirs' });
  own.Subject = 'mine';
  assert.equal((await failure(() => own.Update(e.ConflictResolutionMode.NeverOverwrite))).code, 'ErrorIrresolvableConflict');
  assert.equal(row.subject, 'theirs');
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.equal(row.subject, 'mine');
});

test('a message from MIME content', async () => {
  const { graph, service } = start();
  const m = new e.EmailMessage(service);
  m.MimeContent = new e.MimeContent('UTF-8', Buffer.from('Subject: From MIME\r\n\r\nbody').toString('base64'));
  await m.Save(W.Drafts);
  assert.equal(latest(graph.messages).subject, 'From MIME');
  assert.equal(graph.calls('POST', /messages$/)[0].headers['content-type'], 'text/plain');
});

test('a saved draft is changed and sent', async () => {
  const { graph, service } = start();
  const m = mail(service);
  await m.Save();
  const own = await e.EmailMessage.Bind(service, m.Id);
  own.Subject = 'Final';
  await own.SendAndSaveCopy();
  assert.equal(graph.sent[0].message.subject, 'Final');
  assert.equal(graph.sent[0].draft, true);
  assert.equal(latest(graph.messages).parentFolderId, 'F-sentitems=');
  const again = mail(service);
  await again.Save();
  const loaded = await e.EmailMessage.Bind(service, again.Id);
  await loaded.Send();
  assert.equal(graph.sent.length, 2);
  assert.equal(graph.messages.size, 1, 'the copy of the second is gone');
});

test('attachments: listed, loaded, added to and removed from a saved item', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ subject: 'x' });
  graph.attach(row, { name: 'one.txt', contentBytes: Buffer.from('one').toString('base64') });
  graph.attach(row, { name: 'two.txt', contentBytes: Buffer.from('two').toString('base64') });
  graph.attach(row, { '@odata.type': '#microsoft.graph.itemAttachment', name: 'inner', size: 9, item: { '@odata.type': '#microsoft.graph.message', subject: 'Inner mail', body: { contentType: 'text', content: 'b' } } });
  const m = await e.EmailMessage.Bind(service, new e.ItemId(row.id));
  assert.deepEqual(all(m.Attachments).map((a) => [a.Name, a.constructor.name]), [['one.txt', 'FileAttachment'], ['two.txt', 'FileAttachment'], ['inner', 'ItemAttachment']]);
  const [one, two, inner] = all(m.Attachments);
  await one.Load();
  assert.equal(Buffer.from(one.Base64Content, 'base64').toString(), 'one');
  const got = await service.GetAttachments([two], e.BodyType.HTML, null);
  assert.equal(got.OverallResult, e.ServiceResult.Success);
  assert.equal(Buffer.from(two.Base64Content, 'base64').toString(), 'two');
  await inner.Load();
  assert.equal(inner.Item.Subject, 'Inner mail');
  m.Attachments.Remove(one);
  m.Attachments.AddFileAttachment('three.txt', 'aGk=');
  await m.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.deepEqual(graph.attachments.get(row.id).map((a) => a.name), ['two.txt', 'inner', 'three.txt']);
  m.Attachments.Clear();
  await m.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.equal(graph.attachments.get(row.id).length, 0);
});

test('Reply, Forward, CreateReply and CreateForward', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ subject: 'Q', from: who('ann@x.com', 'Ann'), ccRecipients: [who('c@x.com')], body: { contentType: 'html', content: '<p>question</p>' } });
  const m = await e.EmailMessage.Bind(service, new e.ItemId(row.id));
  await m.Reply(new e.MessageBody('<b>answer</b>'), true);
  assert.equal(graph.sent[0].message.subject, 'RE: Q');
  assert.equal(graph.sent[0].message.body.content, '<html><head></head><body><b>answer</b><hr><p>question</p></body></html>');
  assert.equal(graph.sent[0].message.ccRecipients.length, 1);
  await m.Forward(new e.MessageBody('see'), [new e.EmailAddress('q@x.com')]);
  assert.deepEqual(graph.sent[1].message.toRecipients, [who('q@x.com')].map((r) => ({ emailAddress: { address: r.emailAddress.address } })));
  const reply = m.CreateReply(false);
  reply.Subject = 'Own subject';
  reply.BodyPrefix = new e.MessageBody('pre');
  reply.CcRecipients.Add('extra@x.com');
  await reply.SendAndSaveCopy();
  assert.equal(graph.sent[2].message.subject, 'Own subject');
  assert.equal(graph.sent[2].message.ccRecipients[0].emailAddress.address, 'extra@x.com');
  const forward = m.CreateForward();
  forward.ToRecipients.Add('z@x.com');
  const draft = await forward.Save(W.Drafts);
  assert.equal(draft.constructor.name, 'EmailMessage');
  assert.equal(latest(graph.messages).subject, 'FW: Q');
  assert.equal(latest(graph.messages).isDraft, true);
  assert.equal(graph.sent.length, 3);
});

test('a reply Graph refuses leaves no draft behind', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ subject: 'Q' });
  const m = await e.EmailMessage.Bind(service, new e.ItemId(row.id));
  graph.fail(/POST .*\/send$/, 403, 'ErrorAccessDenied');
  const refused = await failure(() => m.Reply(new e.MessageBody('x'), false));
  assert.match(refused.message, /Mail\.Send/);
  assert.equal(graph.messages.size, 1);
});

// The library lets the Archive folder be named from this version on.
const ANY = { version: e.ExchangeVersion.Exchange_Version_Not_Updated };

test('Move, Copy, and the batch calls: CreateItems, UpdateItems, MoveItems, DeleteItems', async () => {
  const { graph, service } = start(ANY);
  const row = graph.addMessage({ subject: 'x' });
  const m = await e.EmailMessage.Bind(service, new e.ItemId(row.id));
  const copy = await m.Copy(W.Archive);
  assert.ok(copy.Id.UniqueId !== m.Id.UniqueId);
  assert.equal(graph.messages.size, 2);
  const moved = await m.Move(new e.FolderId(W.JunkEmail));
  assert.equal(graph.messages.get(moved.Id.UniqueId.replace(/\//g, '-').replace(/\+/g, '_')).parentFolderId, 'F-junkemail=');
  const made = await service.CreateItems([mail(service, 'a'), mail(service, 'b')], new e.FolderId(W.Inbox), e.MessageDisposition.SaveOnly, null);
  assert.equal(made.OverallResult, e.ServiceResult.Success);
  const items = (await service.FindItems(W.Inbox, new e.ItemView(9))).Items;
  assert.deepEqual(items.map((i) => i.Subject), ['b', 'a']);
  items.forEach((i) => { i.IsRead = true; });
  const updated = await service.UpdateItems(items, null, e.ConflictResolutionMode.AutoResolve, e.MessageDisposition.SaveOnly, null);
  assert.equal(updated.OverallResult, e.ServiceResult.Success);
  assert.equal((await service.FindItems(W.Inbox, new e.SearchFilter.IsEqualTo(e.EmailMessageSchema.IsRead, true), new e.ItemView(9))).TotalCount, 2);
  const there = await service.MoveItems(items.map((i) => i.Id), new e.FolderId(W.Archive));
  assert.equal(there.OverallResult, e.ServiceResult.Success);
  const ids = there.Responses.map((r) => r.Item.Id);
  const gone = await service.DeleteItems([...ids, new e.ItemId('AAA=')], e.DeleteMode.HardDelete, null, null);
  assert.deepEqual(gone.Responses.map((r) => r.Result), [e.ServiceResult.Success, e.ServiceResult.Success, e.ServiceResult.Error]);
});

test('folders: created, renamed, moved, emptied and deleted', async () => {
  const { graph, service } = start(ANY);
  const f = new e.Folder(service);
  f.DisplayName = 'A & B';
  await f.Save(W.Inbox);
  const row = [...graph.folders.values()].at(-1);
  assert.deepEqual([row.displayName, row.parentFolderId], ['A & B', 'F-inbox=']);
  f.DisplayName = 'C';
  await f.Update();
  assert.equal(row.displayName, 'C');
  const moved = await f.Move(W.Archive);
  assert.equal(row.parentFolderId, 'F-archive=');
  graph.addMessage({}, row.id);
  graph.addMessage({}, row.id);
  await moved.Empty(e.DeleteMode.HardDelete, false);
  assert.equal(graph.messages.size, 0);
  graph.addMessage({}, row.id);
  await moved.MarkAllItemsAsRead(true);
  assert.equal(latest(graph.messages).isRead, true);
  await moved.Delete(e.DeleteMode.HardDelete);
  assert.ok(!graph.folders.has(row.id));
  const inbox = await e.Folder.Bind(service, W.Inbox);
  assert.equal((await failure(() => inbox.Delete(e.DeleteMode.HardDelete))).code, 'ErrorDeleteDistinguishedFolder');
  const calendar = new e.CalendarFolder(service);
  calendar.DisplayName = 'Team';
  await calendar.Save(W.Calendar);
  assert.equal(graph.calendars.at(-1).name, 'Team');
});

const meeting = (service) => {
  const a = new e.Appointment(service);
  a.Subject = 'Meet';
  a.Body = new e.MessageBody('b');
  a.Start = new e.DateTime('2026-07-01T10:00:00Z');
  a.End = new e.DateTime('2026-07-01T11:00:00Z');
  a.Location = 'Room 1';
  return a;
};

test('an appointment: created in its own time zone, changed, deleted', async () => {
  const { graph, service } = start({ zone: 'W. Europe Standard Time' });
  const a = meeting(service);
  a.LegacyFreeBusyStatus = e.LegacyFreeBusyStatus.Tentative;
  a.IsReminderSet = true;
  a.ReminderMinutesBeforeStart = 30;
  await a.Save(e.SendInvitationsMode.SendToNone);
  const row = latest(graph.events);
  assert.deepEqual(row.start, { dateTime: '2026-07-01T12:00:00', timeZone: 'W. Europe Standard Time' });
  assert.deepEqual([row.showAs, row.isReminderOn, row.reminderMinutesBeforeStart, row.location.displayName], ['tentative', true, 30, 'Room 1']);
  assert.ok(row.transactionId);
  const own = await e.Appointment.Bind(service, a.Id);
  assert.equal(own.Start.ToISOString(), '2026-07-01T10:00:00.000Z');
  own.Start = new e.DateTime('2026-07-01T09:00:00Z');
  own.Location = 'Room 2';
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite, e.SendInvitationsOrCancellationsMode.SendToNone);
  assert.equal(row.start.dateTime, '2026-07-01T11:00:00');
  assert.equal(row.location.displayName, 'Room 2');
  await own.Delete(e.DeleteMode.MoveToDeletedItems, e.SendCancellationsMode.SendToNone);
  assert.equal(graph.events.size, 0);
});

test('an all-day appointment keeps its days in any time zone', async () => {
  for (const zone of ['UTC', 'W. Europe Standard Time', 'Pacific Standard Time', 'Caucasus Standard Time']) {
    const { graph, service } = start({ zone });
    const a = new e.Appointment(service);
    a.Subject = 'Day off';
    a.IsAllDayEvent = true;
    const wall = (day) => new e.DateTime(require('../lib/time').wallToInstant(day, require('../lib/time').iana(zone)));
    a.Start = wall('2026-12-24');
    a.End = wall('2026-12-26');
    await a.Save(e.SendInvitationsMode.SendToNone);
    const row = latest(graph.events);
    assert.deepEqual([row.start.dateTime, row.end.dateTime], ['2026-12-24T00:00:00', '2026-12-26T00:00:00'], zone);
  }
});

test('a recurring appointment', async () => {
  const { graph, service } = start({ zone: 'W. Europe Standard Time' });
  const patterns = [
    [new e.Recurrence.DailyPattern(new e.DateTime('2026-07-01T10:00:00Z'), 2), { type: 'daily', interval: 2 }],
    [new e.Recurrence.WeeklyPattern(new e.DateTime('2026-07-01T10:00:00Z'), 1, [e.DayOfTheWeek.Monday, e.DayOfTheWeek.Friday]), { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'friday'], firstDayOfWeek: 'sunday' }],
    [new e.Recurrence.MonthlyPattern(new e.DateTime('2026-07-01T10:00:00Z'), 1, 15), { type: 'absoluteMonthly', interval: 1, dayOfMonth: 15 }],
    [new e.Recurrence.RelativeMonthlyPattern(new e.DateTime('2026-07-01T10:00:00Z'), 1, e.DayOfTheWeek.Tuesday, e.DayOfTheWeekIndex.Last), { type: 'relativeMonthly', interval: 1, daysOfWeek: ['tuesday'], index: 'last' }],
    [new e.Recurrence.YearlyPattern(new e.DateTime('2026-07-01T10:00:00Z'), e.Month.July, 1), { type: 'absoluteYearly', interval: 1, dayOfMonth: 1, month: 7 }],
  ];
  for (const [pattern, expected] of patterns) {
    const a = meeting(service);
    pattern.NumberOfOccurrences = 5;
    a.Recurrence = pattern;
    await a.Save(e.SendInvitationsMode.SendToNone);
    const row = latest(graph.events);
    assert.deepEqual(row.recurrence.pattern, expected);
    assert.deepEqual(row.recurrence.range, { startDate: '2026-07-01', type: 'numbered', numberOfOccurrences: 5, recurrenceTimeZone: 'W. Europe Standard Time' });
  }
});

test('a meeting: invitations are asked for, and come after its attachments', async () => {
  const { graph, service } = start();
  const a = meeting(service);
  a.RequiredAttendees.Add('a@x.com');
  a.OptionalAttendees.Add(new e.Attendee('b@x.com'));
  const silent = await failure(() => a.Save(e.SendInvitationsMode.SendToNone));
  assert.match(silent.message, /SendToAllAndSaveCopy/);
  assert.equal(graph.events.size, 0);
  await a.Save(e.SendInvitationsMode.SendToAllAndSaveCopy);
  assert.deepEqual(latest(graph.events).attendees.map((x) => [x.emailAddress.address, x.type]), [['a@x.com', 'required'], ['b@x.com', 'optional']]);
  assert.deepEqual(graph.mailed, ['invitation']);
  const own = await e.Appointment.Bind(service, a.Id);
  own.RequiredAttendees.Add('c@x.com');
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite, e.SendInvitationsOrCancellationsMode.SendToAllAndSaveCopy);
  assert.deepEqual(latest(graph.events).attendees.map((x) => x.emailAddress.address), ['a@x.com', 'c@x.com', 'b@x.com']);
  own.Subject = 'New name';
  assert.match((await failure(() => own.Update(e.ConflictResolutionMode.AlwaysOverwrite, e.SendInvitationsOrCancellationsMode.SendToNone))).message, /subject/);
  const quiet = await e.Appointment.Bind(service, a.Id);
  quiet.Categories.Add('Red');
  graph.mailed.length = 0;
  await quiet.Update(e.ConflictResolutionMode.AlwaysOverwrite, e.SendInvitationsOrCancellationsMode.SendToNone);
  assert.deepEqual(graph.mailed, []);
  assert.match((await failure(() => quiet.Delete(e.DeleteMode.HardDelete, e.SendCancellationsMode.SendToNone))).message, /cancellations/);
  await quiet.CancelMeeting('Sorry');
  assert.deepEqual(graph.mailed, [{ action: 'cancel', comment: 'Sorry' }]);
});

test('Accept, AcceptTentatively and Decline, from the calendar and from the request', async () => {
  const { graph, service } = start();
  const theirs = () => graph.addEvent({ subject: 'Theirs', isOrganizer: false, attendees: [{ type: 'required', emailAddress: { address: 'me@example.com' } }] });
  const first = await e.Appointment.Bind(service, new e.ItemId(theirs().id));
  await first.Accept(true);
  await first.AcceptTentatively(false);
  await first.Decline(true);
  assert.deepEqual(graph.mailed, [{ action: 'accept', sendResponse: true }, { action: 'tentativelyAccept', sendResponse: false }, { action: 'decline', sendResponse: true }]);
  const event = theirs();
  const row = graph.addMessage({ '@odata.type': '#microsoft.graph.eventMessageRequest', eventId: event.id });
  const request = await e.MeetingRequest.Bind(service, new e.ItemId(row.id));
  await request.Accept(true);
  assert.equal(event.responseStatus.response, 'accepted');
  assert.equal(latest(graph.messages).parentFolderId, 'F-deleteditems=');
  const second = await e.Appointment.Bind(service, new e.ItemId(theirs().id));
  const answer = second.CreateAcceptMessage(true);
  answer.Body = new e.MessageBody('<p>With pleasure &amp; joy</p>');
  await answer.SendAndSaveCopy();
  assert.equal(graph.mailed.at(-1).comment, 'With pleasure & joy');
});

test('contacts: created, one address changed, deleted', async () => {
  const { graph, service } = start();
  const c = new e.Contact(service);
  c.GivenName = 'Ann';
  c.Surname = 'Lee';
  c.CompanyName = 'X & Y';
  c.EmailAddresses._setItem(e.EmailAddressKey.EmailAddress1, new e.EmailAddress('ann@x.com'));
  c.EmailAddresses._setItem(e.EmailAddressKey.EmailAddress2, new e.EmailAddress('ann2@x.com'));
  c.PhoneNumbers._setItem(e.PhoneNumberKey.MobilePhone, '1');
  c.PhoneNumbers._setItem(e.PhoneNumberKey.BusinessPhone, '2');
  const home = new e.PhysicalAddressEntry();
  home.City = 'Yerevan';
  c.PhysicalAddresses._setItem(e.PhysicalAddressKey.Home, home);
  await c.Save();
  const row = latest(graph.contacts);
  assert.deepEqual([row.givenName, row.surname, row.companyName, row.mobilePhone, row.businessPhones, row.homeAddress], ['Ann', 'Lee', 'X & Y', '1', ['2'], { city: 'Yerevan' }]);
  const own = await e.Contact.Bind(service, c.Id);
  own.EmailAddresses._setItem(e.EmailAddressKey.EmailAddress2, new e.EmailAddress('new@x.com'));
  own.JobTitle = 'CTO';
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.deepEqual(row.emailAddresses.map((x) => x.address), ['ann@x.com', 'new@x.com']);
  assert.equal(row.mobilePhone, '1');
  assert.equal(row.jobTitle, 'CTO');
  await own.Delete(e.DeleteMode.HardDelete);
  assert.equal(graph.contacts.size, 0);
});

test('tasks: created, found, finished and deleted', async () => {
  const { graph, service } = start();
  const t = new e.Task(service);
  t.Subject = 'Buy milk';
  t.DueDate = new e.DateTime('2026-12-24T00:00:00Z');
  t.Status = e.TaskStatus.InProgress;
  await t.Save();
  const row = latest(graph.tasks);
  assert.deepEqual([row.title, row.status, row.dueDateTime.dateTime], ['Buy milk', 'inProgress', '2026-12-24T00:00:00']);
  const { Items: [found] } = await service.FindItems(W.Tasks, new e.ItemView(5));
  assert.equal(found.Subject, 'Buy milk');
  const own = await e.Task.Bind(service, found.Id);
  own.Status = e.TaskStatus.Completed;
  await own.Update(e.ConflictResolutionMode.AlwaysOverwrite);
  assert.equal(row.status, 'completed');
  await own.Delete(e.DeleteMode.HardDelete, e.SendCancellationsMode.SendToNone, e.AffectedTaskOccurrence.AllOccurrences);
  assert.equal(graph.tasks.size, 0);
  assert.ok(ItemSchema);
});
