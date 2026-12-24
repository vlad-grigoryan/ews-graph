'use strict';
// What must not happen: mail sent twice or unasked, data lost, wrong answers without a word.
const test = require('node:test');
const assert = require('node:assert/strict');
const { ews: e, start, all, failure } = require('./helpers');

const { WellKnownFolderName: W, ItemSchema, SearchFilter: F, DeleteMode, ConflictResolutionMode: C, SendInvitationsOrCancellationsMode: S } = e;
const mail = (service, subject = 'Hello') => {
  const m = new e.EmailMessage(service);
  m.Subject = subject;
  m.ToRecipients.Add('a@x.com');
  return m;
};
const meeting = (service) => {
  const a = new e.Appointment(service);
  a.Subject = 'Meet';
  a.Start = new e.DateTime('2026-07-01T10:00:00Z');
  a.End = new e.DateTime('2026-07-01T11:00:00Z');
  return a;
};
const ewsId = (id) => id.replace(/-/g, '/').replace(/_/g, '+');
const subjects = async (service, filter, view = new e.ItemView(50)) => (await service.FindItems(W.Inbox, filter, view)).Items.map((i) => i.Subject);

test('a send that Graph carried out is not repeated, whatever the answer', async () => {
  for (const [status, headers] of [[503, { 'retry-after': '1' }], [504, {}], [0, {}]]) {
    const { graph, service } = start();
    graph.fail(/sendMail$/, status, '', { headers, after: true });
    const error = await failure(() => mail(service).Send());
    assert.equal(graph.sent.length, 1);
    assert.match(error.message, /may have been carried out/);
  }
  const { graph, service } = start();
  graph.fail(/sendMail$/, 429, 'TooManyRequests', { times: 2 });
  await mail(service).Send();
  assert.equal(graph.sent.length, 1, 'after 429 it is sent again');
});

test('a changed meeting is mailed once', async () => {
  const { graph, service } = start();
  const a = meeting(service);
  a.RequiredAttendees.Add('a@x.com');
  await a.Save(e.SendInvitationsMode.SendToAllAndSaveCopy);
  const own = await e.Appointment.Bind(service, a.Id);
  own.Subject = 'New';
  graph.fail(/PATCH .*events/, 504, '', { after: true });
  await failure(() => own.Update(C.AlwaysOverwrite, S.SendToAllAndSaveCopy));
  assert.equal(graph.calls('PATCH', /events/).length, 1);
});

test('a message that went out is not reported as failed when only the clean-up fails', async () => {
  const { graph, service } = start();
  const m = mail(service);
  m.Attachments.AddFileAttachment('a.txt', 'aGk=');
  graph.fail(/permanentDelete$/, 403, 'ErrorAccessDenied');
  await m.Send();
  assert.equal(graph.sent.length, 1);
});

test('a sent draft goes out whole: headers, thread and sensitivity too', async () => {
  const { graph, service } = start();
  const m = mail(service);
  m.Sensitivity = e.Sensitivity.Private;
  m.InReplyTo = '<1@x.com>';
  m.Attachments.AddFileAttachment('a.txt', 'aGk=');
  await m.Send();
  assert.equal(graph.calls('POST', /sendMail$/).length, 0, 'the draft itself is sent');
  assert.equal(graph.sent[0].message.singleValueExtendedProperties.length, 2);
  assert.equal(graph.messages.size, 0);
});

test('a refused step leaves nothing behind; an open one names what is there', async () => {
  const big = Buffer.alloc(4000000).toString('base64');
  const { graph, service } = start();
  const m = mail(service);
  m.MimeContent = new e.MimeContent('UTF-8', Buffer.from('Subject: x\r\n\r\nb').toString('base64'));
  m.Attachments.AddFileAttachment('big.bin', big);
  graph.fail(/createUploadSession$/, 400, 'ErrorInvalidRequest');
  await failure(() => m.Save(W.Drafts));
  assert.equal(graph.messages.size, 0);

  const a = meeting(service);
  a.RequiredAttendees.Add('a@x.com');
  a.Attachments.AddFileAttachment('a.txt', 'aGk=');
  graph.fail(/PATCH .*events/, 403, 'ErrorAccessDenied');
  await failure(() => a.Save(e.SendInvitationsMode.SendToAllAndSaveCopy));
  assert.equal(graph.events.size, 0);
  graph.fail(/PATCH .*events/, 504, '');
  const again = meeting(service);
  again.RequiredAttendees.Add('a@x.com');
  again.Attachments.AddFileAttachment('a.txt', 'aGk=');
  const error = await failure(() => again.Save(e.SendInvitationsMode.SendToAllAndSaveCopy));
  assert.ok(error.message.includes(ewsId([...graph.events.keys()][0])), error.message);
});

test('the last answer of an upload is lost: the file is there once, and the call succeeds', async () => {
  const { graph, service } = start();
  const m = mail(service);
  await m.Save();
  const own = await e.EmailMessage.Bind(service, m.Id);
  const bytes = Buffer.alloc(9000000, 3);
  own.Attachments.AddFileAttachment('big.bin', bytes.toString('base64'));
  let puts = 0;
  const { fetch } = service.GraphSettings;
  service.GraphSettings.fetch = async (url, options) => {
    const answer = await fetch(url, options);
    if (!url.startsWith('https://upload.') || options.method !== 'PUT') return answer;
    puts += 1;
    if (puts === 1 || puts === 3) throw new TypeError('fetch failed');
    return answer;
  };
  await own.Update(C.AlwaysOverwrite);
  const [files] = [...graph.attachments.values()].filter((list) => list.length);
  assert.equal(files.length, 1);
  assert.ok(Buffer.from(files[0].contentBytes, 'base64').equals(bytes));
});

test('several fields of a contact change together, and the rest stays', async () => {
  const { graph, service } = start();
  const row = graph.addContact({
    displayName: 'Ann', emailAddresses: [{ address: '1@x.com' }, { address: '2@x.com' }, { address: '3@x.com' }], businessPhones: ['b1', 'b2'], mobilePhone: 'm',
    businessAddress: { street: 'S', city: 'C', postalCode: 'P', countryOrRegion: 'AM' },
  });
  const c = await e.Contact.Bind(service, new e.ItemId(row.id));
  c.EmailAddresses._setItem(e.EmailAddressKey.EmailAddress1, new e.EmailAddress('new1@x.com'));
  c.EmailAddresses._setItem(e.EmailAddressKey.EmailAddress2, new e.EmailAddress('new2@x.com'));
  c.PhoneNumbers._setItem(e.PhoneNumberKey.BusinessPhone, 'n1');
  c.PhoneNumbers._setItem(e.PhoneNumberKey.MobilePhone, 'nm');
  const work = c.PhysicalAddresses._getItem(e.PhysicalAddressKey.Business);
  work.Street = 'NS';
  work.City = 'NC';
  c.PhysicalAddresses._setItem(e.PhysicalAddressKey.Business, work); // the library misses a change without this
  await c.Update(C.AlwaysOverwrite);
  assert.deepEqual(row.emailAddresses.map((x) => x.address), ['new1@x.com', 'new2@x.com', '3@x.com']);
  assert.deepEqual([row.businessPhones, row.mobilePhone], [['n1', 'b2'], 'nm']);
  assert.deepEqual(row.businessAddress, { street: 'NS', city: 'NC', postalCode: 'P', countryOrRegion: 'AM' });
});

test('deleting does what it says, or refuses', async () => {
  const { graph, service } = start();
  const t = new e.Task(service);
  t.Subject = 'x';
  await t.Save();
  const task = await e.Task.Bind(service, t.Id);
  assert.match((await failure(() => task.Delete(DeleteMode.MoveToDeletedItems))).message, /for good/);
  assert.equal(graph.tasks.size, 1);
  const event = await e.Appointment.Bind(service, new e.ItemId(graph.addEvent({}).id));
  assert.match((await failure(() => event.Delete(DeleteMode.SoftDelete))).message, /messages only/);
  const bin = graph.folder('deleteditems');
  graph.addMessage({}, bin.id);
  const folder = await e.Folder.Bind(service, new e.FolderId(ewsId(bin.id)));
  assert.equal((await failure(() => folder.Empty(DeleteMode.MoveToDeletedItems, false))).code, 'ErrorCannotEmptyFolder');
  await folder.Empty(DeleteMode.HardDelete, false);
  assert.equal(graph.messages.size, 0);
});

test('the real Sent Items is taken by its id', async () => {
  const { graph, service } = start();
  await mail(service).SendAndSaveCopy(new e.FolderId(ewsId(graph.folder('sentitems').id)));
  assert.equal(graph.sent.length, 1);
  const other = await failure(() => mail(service).SendAndSaveCopy(new e.FolderId(ewsId(graph.folder('inbox').id))));
  assert.match(other.message, /Sent Items only/);
  assert.equal(graph.sent.length, 1);
});

test('what a program sets and Graph cannot keep is refused', async () => {
  const { graph, service } = start();
  const t = new e.Task(service);
  t.Subject = 'x';
  t.PercentComplete = 30;
  assert.match((await failure(() => t.Save())).message, /0 and 100/);
  const a = meeting(service);
  a.ItemClass = 'IPM.Appointment.Mine';
  assert.match((await failure(() => a.Save(e.SendInvitationsMode.SendToNone))).message, /IPM\.Appointment\.Mine/);
  const theirs = graph.addEvent({ isOrganizer: false, attendees: [{ type: 'required', emailAddress: { address: 'me@example.com' } }] });
  const bound = await e.Appointment.Bind(service, new e.ItemId(ewsId(theirs.id)));
  const no = bound.CreateDeclineMessage();
  no.CcRecipients.Add('boss@x.com');
  assert.match((await failure(() => no.SendAndSaveCopy())).message, /CcRecipients/);
  assert.deepEqual(graph.mailed, []);
});

test('filters by the values of enums', async () => {
  const { graph, service } = start();
  for (const importance of ['low', 'normal', 'high']) graph.addMessage({ subject: importance, importance, isRead: true });
  const { Importance: I } = e;
  assert.deepEqual(await subjects(service, new F.IsEqualTo(ItemSchema.Importance, I.High)), ['high']);
  assert.deepEqual((await subjects(service, new F.IsGreaterThanOrEqualTo(ItemSchema.Importance, I.Normal))).sort(), ['high', 'normal']);
  assert.deepEqual((await subjects(service, new F.IsNotEqualTo(ItemSchema.Importance, I.Normal))).sort(), ['high', 'low']);
  const view = new e.ItemView(10);
  view.OrderBy.Add(ItemSchema.Importance, e.SortDirection.Descending);
  assert.deepEqual(await subjects(service, new F.IsEqualTo(e.EmailMessageSchema.IsRead, true), view), ['high', 'normal', 'low']);
  graph.addMessage({ subject: 'secret', singleValueExtendedProperties: [{ id: 'Integer 0x0036', value: '2' }] });
  assert.deepEqual(await subjects(service, new F.IsEqualTo(ItemSchema.Sensitivity, e.Sensitivity.Private)), ['secret']);
  graph.addEvent({ subject: 'away', showAs: 'oof' });
  graph.addEvent({ subject: 'busy', showAs: 'busy' });
  const found = await service.FindItems(W.Calendar, new F.IsEqualTo(e.AppointmentSchema.LegacyFreeBusyStatus, e.LegacyFreeBusyStatus.OOF), new e.ItemView(5));
  assert.deepEqual(found.Items.map((i) => i.Subject), ['away']);
});

test('filters by dates of extended properties, and by words of a body next to another check', async () => {
  const { graph, service } = start();
  const due = new e.ExtendedPropertyDefinition(e.DefaultExtendedPropertySet.Task, 0x8105, e.MapiPropertyType.SystemTime);
  graph.addMessage({ subject: 'A', body: { contentType: 'html', content: '<b>in</b>voice &amp; more' }, singleValueExtendedProperties: [{ id: 'SystemTime {00062003-0000-0000-c000-000000000046} Id 0x8105', value: '2026-12-24T00:00:00Z' }] });
  assert.deepEqual(await subjects(service, new F.IsEqualTo(due, new e.DateTime('2026-12-24T00:00:00Z'))), ['A']);
  const exact = new F.ContainsSubstring(ItemSchema.Subject, 'A', e.ContainmentMode.Substring, e.ComparisonMode.Exact);
  assert.deepEqual(await subjects(service, new F.SearchFilterCollection(e.LogicalOperator.Or, [new F.ContainsSubstring(ItemSchema.Body, 'invoice & more'), exact])), ['A']);
});

test('contacts sorted under a filter', async () => {
  const { graph, service } = start();
  for (const [displayName, surname] of [['b', 'x'], ['a', 'z'], ['c', 'y']]) graph.addContact({ displayName, surname, companyName: 'X' });
  const by = async (field) => {
    const view = new e.ItemView(10);
    view.OrderBy.Add(field, e.SortDirection.Ascending);
    return (await service.FindItems(W.Contacts, new F.IsEqualTo(e.ContactSchema.CompanyName, 'X'), view)).Items.map((c) => c.DisplayName);
  };
  assert.deepEqual(await by(e.ContactSchema.DisplayName), ['a', 'b', 'c']);
  assert.deepEqual(await by(e.ContactSchema.Surname), ['b', 'c', 'a']);
});

test('a text search that Graph cuts off says so', async () => {
  const { graph, service } = start();
  for (let n = 0; n < 1000; n += 1) graph.addMessage({ subject: `report ${n}` });
  const page = await service.FindItems(W.Inbox, 'subject:report', new e.ItemView(10));
  assert.deepEqual([page.Items.length, page.MoreAvailable], [10, true]);
  assert.equal((await failure(() => service.FindItems(W.Inbox, 'subject:report', new e.ItemView(10, 995)))).code, 'ErrorExceededFindCountLimit');
});

test('the UID of an occurrence is its series\', and an imported one is its own', () => {
  const { fromICalUId, toICalUId } = require('../lib/uid');
  const series = `040000008200E00074C5B7101A82E00800000000${'11'.repeat(16)}04000000AABBCCDD`;
  assert.equal(fromICalUId(series.replace('E00800000000', 'E00807EA0C18')), series);
  assert.equal(toICalUId(series), series);
  assert.equal(fromICalUId(toICalUId('meeting-1@example.com')), 'meeting-1@example.com');
  assert.equal(fromICalUId('plain'), 'plain');
});

test('one failing folder does not cost the events of another', async () => {
  const { graph, service } = start();
  const sub = await service.SubscribeToPullNotifications([new e.FolderId(W.Inbox), new e.FolderId(W.Drafts)], 10, null, e.EventType.Created);
  graph.addMessage({ subject: 'n' });
  graph.fail(/drafts.*messages\/delta$/, 503, '', { times: 6 });
  assert.equal((await sub.GetEvents()).AllEvents.length, 1);
  assert.equal((await sub.GetEvents()).AllEvents.length, 0);
});

test('a message moved in is a created one; a gap Graph cannot fill ends the subscription', async () => {
  const { graph, service } = start();
  const old = graph.addMessage({ subject: 'old', receivedDateTime: '2020-01-01T00:00:00Z' }, graph.folder('drafts').id);
  const sub = await service.SubscribeToPullNotifications([new e.FolderId(W.Inbox)], 10, null, e.EventType.NewMail, e.EventType.Created);
  const bound = await e.EmailMessage.Bind(service, new e.ItemId(ewsId(old.id)));
  await bound.Move(W.Inbox);
  assert.deepEqual((await sub.GetEvents()).AllEvents.map((x) => e.EventType[x.EventType]), ['Created']);
  graph.fail(/messages\/delta$/, 410, 'syncStateNotFound');
  assert.equal((await failure(() => sub.GetEvents())).code, 'ErrorExpiredSubscription');
  assert.equal((await failure(() => sub.GetEvents())).code, 'ErrorSubscriptionNotFound');
});

test('a short row of an unknown item is read whole', async () => {
  const { graph, service } = start();
  const sync = (state) => service.SyncFolderItems(new e.FolderId(W.Inbox), new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Subject]), null, 50, e.SyncFolderItemsScope.NormalItems, state);
  const first = await sync(null);
  const row = graph.addMessage({ subject: 'whole' });
  graph.log.at(-1).only = ['isRead'];
  assert.ok(row);
  assert.deepEqual(all(await sync(first.SyncState)).map((c) => c.Item.Subject), ['whole']);
});

test('the recoverable items of a shared mailbox are its own', async () => {
  const { graph, service } = start();
  const view = new e.ItemView(5);
  view.Traversal = e.ItemTraversal.SoftDeleted;
  await service.FindItems(new e.FolderId(W.Inbox, new e.Mailbox('shared@x.com')), view).catch(() => {});
  assert.match(graph.requests.at(-1).path, /^\/users\/shared@x\.com\/mailFolders\/recoverableitemsdeletions/);
});

test('a task keeps the percentage Outlook gave it', async () => {
  const { graph, service } = start();
  const t = new e.Task(service);
  t.Subject = 'half';
  await t.Save();
  const [row] = graph.tasks.values();
  Object.assign(row, { status: 'inProgress', singleValueExtendedProperties: [{ id: 'Double {00062003-0000-0000-c000-000000000046} Id 0x8102', value: '0.5' }] });
  assert.equal((await e.Task.Bind(service, t.Id)).PercentComplete, 50);
  assert.equal((await service.FindItems(W.Tasks, new e.ItemView(5))).Items[0].PercentComplete, 50);
  const own = await e.Task.Bind(service, t.Id);
  own.SetExtendedProperty(new e.ExtendedPropertyDefinition(e.DefaultExtendedPropertySet.PublicStrings, 'x', e.MapiPropertyType.String), 'v');
  assert.match((await failure(() => own.Update(C.AlwaysOverwrite))).message, /cannot be set/);
});

test('a draft is taken back when reading its attachments fails', async () => {
  const { graph, service } = start();
  const m = mail(service);
  m.Attachments.AddFileAttachment('a.txt', 'aGk=');
  graph.fail(/GET .*attachments$/, 403, 'ErrorAccessDenied');
  await failure(() => m.Save());
  assert.equal(graph.messages.size, 0);
});

test('an open answer to a reply does not say that the draft is there', async () => {
  const { graph, service } = start();
  const bound = await e.EmailMessage.Bind(service, new e.ItemId(ewsId(graph.addMessage({}).id)));
  graph.fail(/\/send$/, 504, '', { after: true });
  const error = await failure(() => bound.CreateReply(false).SendAndSaveCopy());
  assert.equal(graph.sent.length, 1);
  assert.match(error.message, /not sent if the draft/);
  assert.doesNotMatch(error.message, /still in the mailbox, with/);
});

test('a throttled upload goes on as long as its parts get through', async () => {
  const { graph, service } = start();
  const { fetch } = service.GraphSettings;
  const seen = new Set();
  service.GraphSettings.fetch = async (url, options) => {
    const range = options.headers && options.headers['Content-Range'];
    if (range && !seen.has(range)) {
      seen.add(range);
      return new Response('{}', { status: 429, headers: { 'retry-after': '1' } });
    }
    return fetch(url, options);
  };
  const m = mail(service);
  m.Attachments.AddFileAttachment('big.bin', Buffer.alloc(30000000).toString('base64'));
  await m.Save();
  assert.ok(seen.size > 6);
  assert.equal([...graph.attachments.values()].flat().length, 1);
});

test('lost events are told after those another folder brought', async () => {
  const { graph, service } = start();
  const sub = await service.SubscribeToPullNotifications([new e.FolderId(W.Inbox), new e.FolderId(W.Drafts)], 10, null, e.EventType.Created);
  graph.addMessage({ subject: 'n' });
  graph.fail(/drafts.*\/messages\/delta$/, 410, 'syncStateNotFound');
  assert.equal((await sub.GetEvents()).AllEvents.length, 1);
  assert.equal((await failure(() => sub.GetEvents())).code, 'ErrorExpiredSubscription');
  assert.equal((await failure(() => sub.GetEvents())).code, 'ErrorSubscriptionNotFound');
});

test('a UID is found in either form', async () => {
  const { graph, service } = start();
  graph.addEvent({ subject: 'coded', iCalUId: require('../lib/uid').toICalUId('a@x.com') });
  graph.addEvent({ subject: 'plain', iCalUId: 'b@x.com' });
  for (const [id, subject] of [['a@x.com', 'coded'], ['b@x.com', 'plain']]) {
    const found = await service.FindItems(W.Calendar, new F.IsEqualTo(e.AppointmentSchema.ICalUid, id), new e.ItemView(5));
    assert.deepEqual(found.Items.map((i) => i.Subject), [subject]);
  }
});
