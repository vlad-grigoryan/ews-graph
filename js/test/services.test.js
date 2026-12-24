'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { ews: e, start, all, failure } = require('./helpers');

const { WellKnownFolderName: W, ItemSchema } = e;
// For free/busy the library sends the dates alone, as the machine's own clock has them.
const window = (from, to) => new e.TimeWindow(new e.DateTime(from), new e.DateTime(to));
const busy = (from, to, more) => ({ status: 'busy', start: { dateTime: `${from}.0000000`, timeZone: 'UTC' }, end: { dateTime: `${to}.0000000`, timeZone: 'UTC' }, ...more });
const HOURS = { daysOfWeek: ['monday', 'tuesday', 'wednesday', 'thursday', 'friday'], startTime: '09:00:00.0000000', endTime: '18:00:00.0000000', timeZone: { name: 'W. Europe Standard Time' } };

test('GetUserAvailability: events, merged view, working hours, and an address nobody has', async () => {
  const { graph, service } = start({ zone: 'Caucasus Standard Time' });
  graph.schedules['a@x.com'] = { availabilityView: '0020', scheduleItems: [busy('2026-12-24T06:00:00', '2026-12-24T07:00:00', { subject: 'A & B', location: 'Room', isMeeting: true })], workingHours: HOURS };
  const result = await service.GetUserAvailability([new e.AttendeeInfo('a@x.com'), new e.AttendeeInfo('no@x.com')], window('2026-12-24T00:00:00', '2026-12-25T00:00:00'), e.AvailabilityData.FreeBusy);
  const [one, none] = result.AttendeesAvailability.Responses;
  assert.equal(none.Result, e.ServiceResult.Error);
  assert.equal(e.ServiceError[none.ErrorCode], 'ErrorMailRecipientNotFound');
  const [event] = one.CalendarEvents;
  assert.equal(event.StartTime.ToISOString(), '2026-12-24T06:00:00.000Z');
  assert.deepEqual([event.FreeBusyStatus, event.Details.Subject, event.Details.IsMeeting], [e.LegacyFreeBusyStatus.Busy, 'A & B', true]);
  assert.deepEqual(one.MergedFreeBusyStatus, [0, 0, 2, 0]);
  assert.equal(one.WorkingHours.DaysOfTheWeek.length, 5);
  const [request] = graph.calls('POST', /getSchedule$/);
  assert.deepEqual(request.body.startTime, { dateTime: '2026-12-24T00:00:00', timeZone: 'Caucasus Standard Time' });
});

test('GetUserAvailability asks for twenty people at a time', async () => {
  const { graph, service } = start();
  const people = Array.from({ length: 45 }, (_, n) => `p${n}@x.com`);
  for (const p of people) graph.schedules[p] = { availabilityView: '0', scheduleItems: [] };
  const result = await service.GetUserAvailability(people.map((p) => new e.AttendeeInfo(p)), window('2026-12-24T00:00:00', '2026-12-25T00:00:00'), e.AvailabilityData.FreeBusy);
  assert.equal(result.AttendeesAvailability.Count, 45);
  assert.deepEqual(graph.calls('POST', /getSchedule$/).map((r) => r.body.schedules.length).sort(), [20, 20, 5]);
});

test('GetUserAvailability suggests times when everybody is free', async () => {
  const { graph, service } = start();
  graph.schedules['a@x.com'] = { availabilityView: '', scheduleItems: [busy('2026-12-24T08:00:00', '2026-12-24T12:00:00')], workingHours: { ...HOURS, timeZone: { name: 'UTC' } } };
  graph.schedules['b@x.com'] = { availabilityView: '', scheduleItems: [busy('2026-12-24T12:00:00', '2026-12-24T14:00:00')] };
  const result = await service.GetUserAvailability([new e.AttendeeInfo('a@x.com'), new e.AttendeeInfo('b@x.com')], window('2026-12-24T00:00:00', '2026-12-25T00:00:00'), e.AvailabilityData.FreeBusyAndSuggestions);
  const [day] = result.Suggestions;
  const best = day.TimeSuggestions.filter((s) => s.Quality === e.SuggestionQuality.Excellent).map((s) => s.MeetingTime.ToISOString().slice(11, 16));
  assert.deepEqual(best, ['14:00', '14:30', '15:00', '15:30', '16:00', '16:30', '17:00']);
  assert.equal(day.Quality, e.SuggestionQuality.Excellent);
});

test('ResolveName: people, groups, contacts, and nobody', async () => {
  const { graph, service } = start();
  graph.users.push({ id: 'u1', displayName: 'Ann Lee', givenName: 'Ann', surname: 'Lee', mail: 'ann@x.com', mailNickname: 'ann', jobTitle: 'CTO', proxyAddresses: ['SMTP:ann@x.com'], businessPhones: ['1'] });
  graph.groups.push({ id: 'g1', displayName: 'Annex', mail: 'annex@x.com', mailEnabled: true, groupTypes: [], proxyAddresses: [] });
  graph.addContact({ displayName: 'Anna Own', emailAddresses: [{ address: 'anna@y.com', name: 'Anna' }] });
  const found = await service.ResolveName('Ann');
  assert.deepEqual(all(found).map((r) => [r.Mailbox.Name, r.Mailbox.Address]), [['Ann Lee', 'ann@x.com'], ['Annex', 'annex@x.com'], ['Anna', 'anna@y.com']]);
  const full = await service.ResolveName('ann@x.com', e.ResolveNameSearchLocation.DirectoryOnly, true);
  assert.equal(all(full)[0].Contact.JobTitle, 'CTO');
  assert.equal((await service.ResolveName('nobody')).Count, 0);
  assert.equal((await service.ResolveName('Ann Lee', e.ResolveNameSearchLocation.DirectoryOnly, false)).Count, 1);
});

test('ExpandGroup, GetRoomLists and GetRooms', async () => {
  const { graph, service } = start();
  graph.groups.push({ id: 'g1', displayName: 'Team', mail: 'team@x.com', mailEnabled: true, proxyAddresses: ['smtp:team@x.com'] });
  graph.members.g1 = [{ '@odata.type': '#microsoft.graph.user', displayName: 'Ann', mail: 'ann@x.com' }, { '@odata.type': '#microsoft.graph.device', displayName: 'PC' }];
  graph.roomLists.push({ displayName: 'Building 1', emailAddress: 'b1@x.com' });
  graph.rooms['b1@x.com'] = [{ displayName: 'Room 1', emailAddress: 'r1@x.com' }, { displayName: 'Room 2', emailAddress: 'r2@x.com' }];
  assert.deepEqual((await service.ExpandGroup('team@x.com')).Members.map((m) => m.Address), ['ann@x.com']);
  assert.deepEqual((await service.ExpandGroup('b1@x.com')).Members.map((m) => m.Address), ['r1@x.com', 'r2@x.com']);
  const lists = await service.GetRoomLists();
  assert.deepEqual(all(lists).map((l) => [l.Name, l.Address]), [['Building 1', 'b1@x.com']]);
  assert.deepEqual((await service.GetRooms(new e.EmailAddress('b1@x.com'))).map((r) => [r.Name, r.Address]), [['Room 1', 'r1@x.com'], ['Room 2', 'r2@x.com']]);
  assert.equal((await failure(() => service.ExpandGroup('none@x.com'))).code, 'ErrorNameResolutionNoResults');
});

test('ConvertId between the forms of an id', async () => {
  const { service } = start();
  const id = 'AAMk/abc+def=';
  const owa = await service.ConvertId(new e.AlternateId(e.IdFormat.EwsId, id, 'a@x.com'), e.IdFormat.OwaId);
  assert.equal(owa.UniqueId, 'AAMk%2Fabc%2Bdef%3D');
  const hex = await service.ConvertId(new e.AlternateId(e.IdFormat.EwsId, id, 'a@x.com'), e.IdFormat.HexEntryId);
  assert.equal(hex.UniqueId, Buffer.from('AAMk-abc_def=').toString('hex').toUpperCase());
  const back = await service.ConvertId(new e.AlternateId(e.IdFormat.HexEntryId, hex.UniqueId, 'a@x.com'), e.IdFormat.EwsId);
  assert.equal(back.UniqueId, id);
  assert.match((await failure(() => service.ConvertId(new e.AlternateId(e.IdFormat.StoreId, id, 'a@x.com'), e.IdFormat.EwsId))).message, /StoreId/);
});

test('GetServerTimeZones: all of them, or some, with their clock changes', async () => {
  const { service } = start();
  const every = await service.GetServerTimeZones();
  assert.ok(every.length > 130);
  assert.ok(every.some((z) => z.Id === 'W. Europe Standard Time'));
  const [rule] = every.find((z) => z.Id === 'Eastern Standard Time')._adjustmentRules;
  assert.deepEqual([rule.DaylightTransitionStart, rule.DaylightTransitionEnd].map((t) => [t.Month, Number(t.Week), t.TimeOfDay.Hour]), [[3, 2, 2], [11, 1, 2]]);
  const { GetServerTimeZonesRequest } = require('ews-javascript-api/js/Core/Requests/GetServerTimeZonesRequest');
  const request = new GetServerTimeZonesRequest(service);
  request.Ids = ['W. Europe Standard Time', 'Nowhere'];
  const some = (await request.Execute()).Responses[0].TimeZones;
  assert.deepEqual(some.map((z) => z.Id), ['W. Europe Standard Time']);
});

test('automatic replies', async () => {
  const { graph, service } = start();
  const settings = await service.GetUserOofSettings('me@example.com');
  assert.equal(settings.State, e.OofState.Disabled);
  settings.State = e.OofState.Scheduled;
  settings.ExternalAudience = e.OofExternalAudience.All;
  settings.Duration = window('2026-12-24T00:00:00Z', '2026-12-26T00:00:00Z');
  settings.InternalReply = new e.OofReply('Away & <b>happy</b>');
  settings.ExternalReply = new e.OofReply('Away');
  await service.SetUserOofSettings('me@example.com', settings);
  const saved = graph.settings.automaticRepliesSetting;
  assert.deepEqual([saved.status, saved.externalAudience, saved.internalReplyMessage, saved.scheduledEndDateTime.dateTime], ['scheduled', 'all', 'Away & <b>happy</b>', '2026-12-26T00:00:00']);
  const again = await service.GetUserOofSettings('me@example.com');
  assert.equal(again.InternalReply.Message, 'Away & <b>happy</b>');
  assert.equal(again.Duration.EndTime.ToISOString(), '2026-12-26T00:00:00.000Z');
});

const kinds = (changes) => all(changes).map((c) => [e.ChangeType[c.ChangeType], c.Item ? c.Item.Subject : c.ItemId.UniqueId]);

test('SyncFolderItems: new, changed, read, deleted; in pages; the state survives a restart', async () => {
  const { graph, service } = start();
  const rows = ['a', 'b', 'c'].map((subject) => graph.addMessage({ subject }));
  const set = new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Subject]);
  const sync = (state, size = 512) => service.SyncFolderItems(new e.FolderId(W.Inbox), set, null, size, e.SyncFolderItemsScope.NormalItems, state);
  let page = await sync(null, 2);
  assert.deepEqual([kinds(page), page.MoreChangesAvailable], [[['Create', 'a'], ['Create', 'b']], true]);
  page = await sync(page.SyncState, 2);
  assert.deepEqual([kinds(page), page.MoreChangesAvailable], [[['Create', 'c']], false]);
  assert.equal((await sync(page.SyncState)).Count, 0);
  graph.touch(rows[0], { subject: 'a2' }, 'messages');
  graph.touch(rows[1], { isRead: true }, 'messages');
  graph.remove('messages', rows[2]);
  graph.addMessage({ subject: 'd' });
  const next = await sync(page.SyncState);
  assert.deepEqual(kinds(next), [['Update', 'a2'], ['ReadFlagChange', 'M/0003+x='], ['Delete', 'M/0005+x='], ['Create', 'd']]);
  assert.equal(all(next)[1].IsRead, true);
  assert.deepEqual(kinds(await sync(page.SyncState)), kinds(next), 'an old state gives the same again');
  assert.equal((await sync(next.SyncState)).Count, 0);
  assert.equal((await failure(() => sync('H4sIAAAAAAAEAO29'))).code, 'ErrorInvalidSyncStateData');
});

test('SyncFolderItems reads what delta cannot give: sizes and extended properties', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'a', singleValueExtendedProperties: [{ id: 'Integer 0x0E08', value: '77' }] });
  const page = await service.SyncFolderItems(new e.FolderId(W.Inbox), new e.PropertySet(e.BasePropertySet.IdOnly, [ItemSchema.Subject, ItemSchema.Size]), null, 10, e.SyncFolderItemsScope.NormalItems, null);
  assert.equal(all(page)[0].Item.Size, 77);
});

test('SyncFolderItems of a calendar and of contacts', async () => {
  const { graph, service } = start();
  const one = graph.addEvent({ subject: 'one' });
  const two = graph.addEvent({ subject: 'two' });
  const sync = (folder, state) => service.SyncFolderItems(new e.FolderId(folder), e.PropertySet.FirstClassProperties, null, 100, e.SyncFolderItemsScope.NormalItems, state);
  const first = await sync(W.Calendar, null);
  assert.deepEqual(kinds(first), [['Create', 'one'], ['Create', 'two']]);
  assert.equal(all(first)[0].Item.constructor.name, 'Appointment');
  graph.touch(one, { subject: 'uno' });
  graph.events.delete(two.id);
  assert.deepEqual(kinds(await sync(W.Calendar, first.SyncState)), [['Update', 'uno'], ['Delete', two.id.replace(/-/g, '/').replace(/_/g, '+')]]);
  graph.addContact({ displayName: 'Ann' });
  const people = await sync(W.Contacts, null);
  assert.equal(all(people)[0].Item.DisplayName, 'Ann');
  assert.equal((await failure(() => sync(W.Inbox, people.SyncState))).code, 'ErrorInvalidSyncStateData');
});

test('SyncFolderHierarchy', async () => {
  const { graph, service } = start();
  const row = graph.addFolder({ displayName: 'Projects' });
  const first = await service.SyncFolderHierarchy(e.PropertySet.FirstClassProperties, null);
  const names = all(first).map((c) => c.Folder.DisplayName);
  assert.ok(names.includes('Inbox') && names.includes('Projects') && names.includes('Calendar'));
  row.displayName = 'Renamed';
  const next = await service.SyncFolderHierarchy(e.PropertySet.FirstClassProperties, first.SyncState);
  assert.deepEqual(all(next).map((c) => [e.ChangeType[c.ChangeType], c.Folder.DisplayName]), [['Update', 'Renamed']]);
  graph.folders.delete(row.id);
  const last = await service.SyncFolderHierarchy(e.PropertySet.FirstClassProperties, next.SyncState);
  assert.deepEqual(all(last).map((c) => e.ChangeType[c.ChangeType]), ['Delete']);
});

const types = (events) => events.map((x) => e.EventType[x.EventType]);

test('pull subscriptions', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'old' });
  const sub = await service.SubscribeToPullNotifications([new e.FolderId(W.Inbox)], 10, null, e.EventType.NewMail, e.EventType.Created, e.EventType.Modified, e.EventType.Deleted);
  assert.equal(all({ Count: 0 }).length, 0);
  assert.deepEqual(types((await sub.GetEvents()).AllEvents), []);
  const now = new Date(Date.now() + 1000).toISOString();
  const row = graph.addMessage({ subject: 'new', receivedDateTime: now });
  const got = await sub.GetEvents();
  assert.deepEqual(types(got.AllEvents), ['Created', 'NewMail']);
  assert.equal(got.ItemEvents[0].ItemId.UniqueId, row.id.replace(/-/g, '/').replace(/_/g, '+'));
  assert.equal(got.ItemEvents[0].ParentFolderId.UniqueId, 'F/inbox=');
  graph.touch(row, { subject: 'x' }, 'messages');
  assert.deepEqual(types((await sub.GetEvents()).AllEvents), ['Modified']);
  graph.remove('messages', row);
  assert.deepEqual(types((await sub.GetEvents()).AllEvents), ['Deleted']);
  assert.deepEqual(types((await sub.GetEvents()).AllEvents), []);
  await sub.Unsubscribe();
  assert.equal((await failure(() => service.SubscribeToPushNotifications([new e.FolderId(W.Inbox)], new e.Uri('ftp://x.com'), 5, null, e.EventType.NewMail))).code, 'ErrorInvalidPushSubscriptionUrl');
});

const until = async (check) => {
  for (let n = 0; n < 200; n += 1) {
    if (check()) return;
    await new Promise((resolve) => { setTimeout(resolve, 10); });
  }
  throw new Error('waited in vain');
};

test('streaming notifications: Open, events, Close, RemoveSubscription, Unsubscribe', async () => {
  const { graph, service } = start();
  const mail = await service.SubscribeToStreamingNotifications([new e.FolderId(W.Inbox)], e.EventType.NewMail);
  const calendar = await service.SubscribeToStreamingNotifications([new e.FolderId(W.Calendar)], e.EventType.Created, e.EventType.Modified, e.EventType.Deleted);
  const connection = new e.StreamingSubscriptionConnection(service, 1);
  connection.AddSubscription(mail);
  connection.AddSubscription(calendar);
  const seen = [];
  const closed = [];
  connection.OnNotificationEvent.push((_, args) => { for (const x of args.Events) seen.push([args.Subscription.Id === mail.Id ? 'mail' : 'calendar', e.EventType[x.EventType], x.ItemId.UniqueId]); });
  connection.OnDisconnect.push((_, args) => closed.push(args.Exception));
  connection.Open();
  await until(() => connection.IsOpen);
  const now = new Date(Date.now() + 1000).toISOString();
  graph.addMessage({ subject: 'n', receivedDateTime: now });
  await until(() => seen.length === 1);
  const event = graph.addEvent({ subject: 'e' });
  await until(() => seen.length === 2);
  graph.touch(event, { subject: 'e2' });
  await until(() => seen.length === 3);
  assert.deepEqual(seen.map(([from, type]) => [from, type]), [['mail', 'NewMail'], ['calendar', 'Created'], ['calendar', 'Modified']]);
  const loaded = await e.EmailMessage.Bind(service, new e.ItemId(seen[0][2]));
  assert.equal(loaded.Subject, 'n');
  connection.Close();
  assert.equal(connection.IsOpen, false);
  await until(() => closed.length === 1);
  const quiet = graph.requests.length;
  await new Promise((resolve) => { setTimeout(resolve, 50); });
  assert.ok(graph.requests.length <= quiet + 1, 'nothing is asked after Close');
  connection.RemoveSubscription(calendar);
  await calendar.Unsubscribe();
  await mail.Unsubscribe();
  assert.equal((await failure(() => mail.Unsubscribe())).code, 'ErrorSubscriptionNotFound');
});

test('two connections on one service close apart; a connection ends at its lifetime', async () => {
  const { graph, service } = start();
  service.GraphSettings.minute = 0.0005; // a minute of a connection's life, for this test
  const open = async () => {
    const connection = new e.StreamingSubscriptionConnection(service, 30);
    connection.AddSubscription(await service.SubscribeToStreamingNotifications([new e.FolderId(W.Inbox)], e.EventType.NewMail));
    connection.count = 0;
    connection.ended = 0;
    connection.OnNotificationEvent.push(() => { connection.count += 1; });
    connection.OnDisconnect.push(() => { connection.ended += 1; });
    connection.Open();
    await until(() => connection.IsOpen);
    return connection;
  };
  const one = await open();
  const two = await open();
  one.Close();
  graph.addMessage({ receivedDateTime: new Date(Date.now() + 1000).toISOString() });
  await until(() => two.count === 1);
  assert.deepEqual([one.count, one.IsOpen], [0, false]);
  await until(() => two.ended === 1);
  assert.equal(two.IsOpen, false);
  two.Open();
  await until(() => two.IsOpen);
  two.Close();
  two.Dispose();
  assert.throws(() => two.Open());
});

test('AutodiscoverUrl and GetUserSettings', async () => {
  const { graph, service } = start();
  await service.AutodiscoverUrl('me@example.com', () => true);
  assert.equal(service.Url.ToString(), 'https://outlook.office365.com/EWS/Exchange.asmx');
  graph.users.push({ id: 'u', displayName: 'Ann & Co', mail: 'ann@x.com' });
  const auto = new e.AutodiscoverService('x.com', e.ExchangeVersion.Exchange2013);
  auto.Credentials = service.Credentials;
  auto.GraphSettings = { fetch: graph.fetch };
  auto.RedirectionUrlValidationCallback = () => true;
  const answer = await auto.GetUserSettings('ann@x.com', [e.UserSettingName.UserDisplayName, e.UserSettingName.ExternalEwsUrl, e.UserSettingName.UserDN]);
  assert.equal(answer.ErrorCode, e.AutodiscoverErrorCode.NoError);
  const value = (name) => answer.GetSettingValue(name);
  assert.equal(value(e.UserSettingName.UserDisplayName), 'Ann & Co');
  assert.equal(value(e.UserSettingName.ExternalEwsUrl), 'https://outlook.office365.com/EWS/Exchange.asmx');
  assert.equal(answer.UserSettingErrors.length, 1);
});

test('ConfigureXHR and an XHR provider change nothing; the original library stays as it was', async () => {
  const { graph, service } = start();
  let asked = 0;
  const provider = { xhr: async () => { asked += 1; throw new Error('EWS was asked'); }, xhrStream() {}, disconnect() {}, apiName: 'x' };
  e.ConfigurationApi.ConfigureXHR(provider);
  service.XHRApi = provider;
  graph.addMessage({ subject: 's' });
  assert.equal((await service.FindItems(W.Inbox, new e.ItemView(1))).Items.length, 1);
  assert.equal(asked, 0);
  const lib = require('ews-javascript-api');
  assert.notEqual(lib.ExchangeService, e.ExchangeService);
  const old = new lib.ExchangeService(lib.ExchangeVersion.Exchange2013);
  old.Url = new lib.Uri('https://example.com/ews');
  old.Credentials = new lib.OAuthCredentials('a.b.c');
  let sent;
  old.XHRApi = { ...provider, xhr: async (o) => { sent = o.data; throw new Error('stop'); } };
  const m = new lib.EmailMessage(old);
  m.Subject = 'a &amp; b';
  await assert.rejects(async () => { try { await m.Save(); } catch (error) { throw new Error(String(error)); } });
  assert.match(sent, /<t:Subject>a &amp; b<\/t:Subject>/);
});
