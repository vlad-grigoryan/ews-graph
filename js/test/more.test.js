'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { ews, start, all, failure } = require('./helpers');

const { WellKnownFolderName: W, FolderId, Mailbox } = ews;

// --- inbox rules -----------------------------------------------------------------------------------------

const aRule = (name = 'Partners') => {
  const rule = new ews.Rule();
  rule.DisplayName = name;
  rule.Priority = 1;
  rule.Conditions.ContainsSubjectStrings.Add('Smith & Co');
  rule.Conditions.FromAddresses.Add('ann@example.com');
  rule.Conditions.WithinSizeRange.MinimumSize = 5;
  rule.Conditions.IsNonDeliveryReport = true;
  rule.Conditions.FlaggedForAction = ews.FlaggedForAction.FYI;
  rule.Exceptions.Importance = ews.Importance.High;
  rule.Actions.MoveToFolder = new FolderId(W.JunkEmail);
  rule.Actions.ForwardToRecipients.Add('bob@example.com');
  rule.Actions.StopProcessingRules = true;
  return rule;
};

test('an inbox rule is created, read, changed and deleted', async () => {
  const { graph, service } = start();
  await service.UpdateInboxRules([new ews.CreateRuleOperation(aRule())], true);
  const [made] = graph.rules;
  assert.deepEqual(made.conditions, {
    subjectContains: ['Smith & Co'], fromAddresses: [{ emailAddress: { address: 'ann@example.com' } }], isNonDeliveryReport: true, messageActionFlag: 'fyi', withinSizeRange: { minimumSize: 5 },
  });
  assert.deepEqual(made.exceptions, { importance: 'high' });
  assert.deepEqual(made.actions, { moveToFolder: 'F-junkemail=', forwardTo: [{ emailAddress: { address: 'bob@example.com' } }], stopProcessingRules: true });

  const [rule] = [...(await service.GetInboxRules()).rules];
  assert.equal(rule.DisplayName, 'Partners');
  assert.equal(rule.IsNotSupported, false);
  assert.equal(rule.Conditions.ContainsSubjectStrings._getItem(0), 'Smith & Co');
  assert.equal(rule.Conditions.FromAddresses._getItem(0).Address, 'ann@example.com');
  assert.equal(rule.Conditions.FlaggedForAction, ews.FlaggedForAction.FYI);
  assert.equal(Number(rule.Conditions.WithinSizeRange.MinimumSize), 5);
  assert.equal(rule.Actions.ForwardToRecipients.Count, 1);
  assert.equal(rule.Actions.ForwardToRecipients._getItem(0).Address, 'bob@example.com');
  assert.equal(rule.Actions.MoveToFolder.UniqueId, 'F/junkemail=');

  rule.DisplayName = 'Partners 2';
  rule.IsEnabled = false;
  await service.UpdateInboxRules([new ews.SetRuleOperation(rule)], true);
  assert.equal(graph.rules[0].displayName, 'Partners 2');
  assert.equal(graph.rules[0].isEnabled, false);
  assert.equal(graph.rules[0].actions.forwardTo[0].emailAddress.address, 'bob@example.com');
  await service.UpdateInboxRules([new ews.DeleteRuleOperation(rule.Id)], true);
  assert.equal(graph.rules.length, 0);
  assert.equal([...(await service.GetInboxRules()).rules].length, 0);
});

test('a rule Graph cannot hold is refused before any change', async () => {
  const { graph, service } = start();
  const odd = aRule('Odd');
  odd.Conditions.ItemClasses.Add('IPM.Note.Mine');
  const { error, message } = await failure(() => service.UpdateInboxRules([new ews.CreateRuleOperation(aRule()), new ews.CreateRuleOperation(odd)], true));
  assert.match(message, /item classes/);
  assert.equal(graph.rules.length, 0);
  const [operation] = all(error.Errors);
  assert.equal(operation.Operation.Rule.DisplayName, 'Odd');
  assert.equal(operation._getItem(0).ErrorCode, ews.RuleErrorCode.UnsupportedRule);
  assert.equal(operation._getItem(0).RuleProperty, ews.RuleProperty.ConditionItemClasses);
  graph.rules.push({ id: 'R1', displayName: 'Outlook only', sequence: 1, isEnabled: true, isReadOnly: true, conditions: {}, actions: {} });
  const [rule] = [...(await service.GetInboxRules()).rules];
  assert.equal(rule.IsNotSupported, true);
  await failure(() => service.UpdateInboxRules([new ews.DeleteRuleOperation('R1')], true));
  assert.equal(graph.rules.length, 1);
});

// --- delegates and calendar permissions --------------------------------------------------------------------

const me = () => new Mailbox('me@example.com');
const aDelegate = (address = 'ann@example.com') => {
  const user = new ews.DelegateUser(address);
  user.Permissions.CalendarFolderPermissionLevel = ews.DelegateFolderPermissionLevel.Editor;
  user.ReceiveCopiesOfMeetingMessages = true;
  return user;
};

test('delegates are added, read, changed and removed', async () => {
  const { graph, service } = start();
  const [added] = [...await service.AddDelegates(me(), ews.MeetingRequestsDeliveryScope.DelegatesAndMe, [aDelegate()])];
  assert.equal(added.Result, ews.ServiceResult.Success);
  assert.equal(graph.permissions[1].role, 'delegateWithoutPrivateEventAccess');
  assert.equal(graph.settings.delegateMeetingMessageDeliveryOptions, 'sendToDelegateAndPrincipal');
  let info = await service.GetDelegates(me(), true);
  assert.equal(info.MeetingRequestsDeliveryScope, ews.MeetingRequestsDeliveryScope.DelegatesAndMe);
  assert.equal(info.DelegateUserResponses.length, 1);
  const user = info.DelegateUserResponses[0].DelegateUser;
  assert.equal(user.UserId.PrimarySmtpAddress, 'ann@example.com');
  assert.equal(user.Permissions.CalendarFolderPermissionLevel, ews.DelegateFolderPermissionLevel.Editor);
  assert.equal(user.ViewPrivateItems, false);
  user.ViewPrivateItems = true;
  await service.UpdateDelegates(me(), ews.MeetingRequestsDeliveryScope.DelegatesOnly, [user]);
  assert.equal(graph.permissions[1].role, 'delegateWithPrivateEventAccess');
  const [again] = [...await service.AddDelegates(me(), null, [aDelegate()])];
  assert.equal(again.ErrorCode, ews.ServiceError.ErrorDelegateAlreadyExists);
  await service.RemoveDelegates(me(), [new ews.UserId('ann@example.com')]);
  assert.equal(graph.permissions.length, 1);
  info = await service.GetDelegates(me(), true);
  assert.equal(info.DelegateUserResponses.length, 0);
});

test('a delegate with rights Graph does not have is refused, not made weaker', async () => {
  const { graph, service } = start();
  const user = aDelegate();
  user.Permissions.InboxFolderPermissionLevel = ews.DelegateFolderPermissionLevel.Reviewer;
  const [answer] = [...await service.AddDelegates(me(), null, [user])];
  assert.equal(answer.Result, ews.ServiceResult.Error);
  assert.match(answer.ErrorMessage, /Inbox/);
  assert.equal(graph.permissions.length, 1);
});

test('the permissions of a calendar are read and changed', async () => {
  const { graph, service } = start();
  const properties = new ews.PropertySet(ews.BasePropertySet.IdOnly, ews.FolderSchema.Permissions);
  const calendar = await ews.CalendarFolder.Bind(service, new FolderId(W.Calendar), properties);
  assert.equal(calendar.Permissions.Count, 1);
  assert.equal(calendar.Permissions._getItem(0).UserId.StandardUser, ews.StandardUser.Default);
  assert.equal(calendar.Permissions._getItem(0).PermissionLevel, ews.FolderPermissionLevel.FreeBusyTimeOnly);
  calendar.Permissions.Add(new ews.FolderPermission('ann@example.com', ews.FolderPermissionLevel.Reviewer));
  await calendar.Update();
  assert.deepEqual(graph.permissions.map((p) => p.role), ['freeBusyRead', 'read']);
  const more = new ews.CalendarFolder(service);
  more.DisplayName = 'Team';
  more.Permissions.Add(new ews.FolderPermission('bob@example.com', ews.FolderPermissionLevel.Editor));
  await more.Save(W.Calendar);
  assert.equal(graph.calendars[1].permissions[0].role, 'write');
});

test('a mail folder keeps extended properties and a class of its own', async () => {
  const { service } = start();
  const mine = new ews.ExtendedPropertyDefinition(ews.DefaultExtendedPropertySet.PublicStrings, 'Mine', ews.MapiPropertyType.String);
  const folder = new ews.Folder(service);
  folder.DisplayName = 'Queue';
  folder.FolderClass = 'IPF.Note.Queue';
  folder.SetExtendedProperty(mine, 'one');
  await folder.Save(W.Inbox);
  const read = await ews.Folder.Bind(service, folder.Id, new ews.PropertySet(ews.BasePropertySet.FirstClassProperties, mine));
  assert.equal(read.FolderClass, 'IPF.Note.Queue');
  assert.equal(read.ExtendedProperties._getItem(0).Value, 'one');
  read.SetExtendedProperty(mine, 'two');
  await read.Update();
  const view = new ews.FolderView(10);
  view.PropertySet = new ews.PropertySet(ews.BasePropertySet.IdOnly, mine);
  const found = await service.FindFolders(W.Inbox, view);
  assert.equal(found.Folders[0].ExtendedProperties._getItem(0).Value, 'two');
});

// --- contact groups ------------------------------------------------------------------------------------------

test('a contact group is saved, read, changed, expanded and deleted', async () => {
  const { graph, service } = start();
  const contact = graph.addContact({ displayName: 'Cy', emailAddresses: [{ address: 'cy@example.com', name: 'Cy' }] });
  const inner = new ews.ContactGroup(service);
  inner.DisplayName = 'Inner';
  await inner.Save();
  const group = new ews.ContactGroup(service);
  group.DisplayName = 'Team';
  group.Members.AddOneOff('Ann', 'ann@example.com');
  group.Members.AddDirectoryUser('bob@example.com');
  group.Members.AddPersonalContact(new ews.ItemId(contact.id));
  group.Members.AddContactGroup(inner.Id);
  await group.Save();
  assert.deepEqual(graph.personal[1].members.map((m) => [m.type, m.id]), [['oneOff', 'ann@example.com'], ['mailbox', 'bob@example.com'], ['contact', 'cy@example.com'], ['privateDL', `key-${graph.personal[0].personId}`]]);

  const read = await ews.ContactGroup.Bind(service, group.Id);
  assert.ok(read instanceof ews.ContactGroup);
  assert.equal(read.DisplayName, 'Team');
  assert.equal(read.ItemClass, 'IPM.DistList');
  assert.deepEqual(all(read.Members).map((m) => m.AddressInformation.Address || m.AddressInformation.Name), ['ann@example.com', 'bob@example.com', 'cy@example.com', 'Inner']);
  assert.equal(all(read.Members)[3].AddressInformation.Id.UniqueId, inner.Id.UniqueId);
  read.DisplayName = 'Team 2';
  read.Members.RemoveAt(0);
  read.Members.Add(new ews.GroupMember('dan@example.com'));
  await read.Update(ews.ConflictResolutionMode.AutoResolve);
  assert.equal(graph.personal[1].displayName, 'Team 2');
  assert.deepEqual(graph.personal[1].members.map((m) => m.id), ['bob@example.com', 'cy@example.com', `key-${graph.personal[0].personId}`, 'dan@example.com']);

  const members = await service.ExpandGroup(group.Id);
  assert.deepEqual(members.Members.map((m) => m.Address), ['bob@example.com', 'cy@example.com', undefined, 'dan@example.com'].map((a) => a || members.Members[2].Address));
  const names = await service.ResolveName('team', ews.ResolveNameSearchLocation.ContactsOnly, false);
  assert.equal(names._getItem(0).Mailbox.MailboxType, ews.MailboxType.ContactGroup);
  await read.Delete(ews.DeleteMode.HardDelete);
  assert.equal(graph.personal.length, 1);
});

test('contact groups are found among the contacts, in one order, page by page', async () => {
  const { graph, service } = start();
  ['Ada', 'Cy', 'Eve'].forEach((displayName) => graph.addContact({ displayName }));
  for (const name of ['Bees', 'Dogs']) {
    const group = new ews.ContactGroup(service);
    group.DisplayName = name;
    await group.Save();
  }
  const view = new ews.ItemView(2);
  view.OrderBy.Add(ews.ContactSchema.DisplayName, ews.SortDirection.Ascending);
  const seen = [];
  for (;;) {
    const page = await service.FindItems(W.Contacts, view);
    assert.equal(page.TotalCount, 5);
    seen.push(...page.Items.map((i) => i.DisplayName));
    if (!page.MoreAvailable) break;
    view.Offset = page.NextPageOffset;
  }
  assert.deepEqual(seen, ['Ada', 'Bees', 'Cy', 'Dogs', 'Eve']);
  const only = await service.FindItems(W.Contacts, new ews.SearchFilter.IsEqualTo(ews.ItemSchema.ItemClass, 'IPM.DistList'), new ews.ItemView(10));
  assert.deepEqual(only.Items.map((i) => i.DisplayName), ['Bees', 'Dogs']);
  const one = await service.FindItems(W.Contacts, new ews.SearchFilter.ContainsSubstring(ews.ContactSchema.DisplayName, 'dog'), view.OrderBy && new ews.ItemView(10));
  assert.deepEqual(one.Items.map((i) => i.DisplayName), ['Dogs']);
});

// --- search folders ----------------------------------------------------------------------------------------------

test('a search folder is saved, read and changed', async () => {
  const { graph, service } = start();
  const folder = new ews.SearchFolder(service);
  folder.DisplayName = 'Unread';
  folder.SearchParameters.SearchFilter = new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false);
  folder.SearchParameters.RootFolderIds.Add(W.Inbox);
  folder.SearchParameters.Traversal = ews.SearchFolderTraversal.Deep;
  await folder.Save(W.SearchFolders);
  const row = [...graph.folders.values()].find((f) => f.displayName === 'Unread');
  assert.equal(row['@odata.type'], 'microsoft.graph.mailSearchFolder');
  assert.deepEqual([row.filterQuery, row.sourceFolderIds, row.includeNestedFolders, row.parentFolderId], ['isRead eq false', ['F-inbox='], true, 'F-searchfolders=']);
  const read = await ews.SearchFolder.Bind(service, folder.Id);
  assert.ok(read instanceof ews.SearchFolder);
  assert.equal(read.SearchParameters.Traversal, ews.SearchFolderTraversal.Deep);
  assert.equal(read.SearchParameters.RootFolderIds._getItem(0).UniqueId, 'F/inbox=');
  read.SearchParameters.SearchFilter = new ews.SearchFilter.IsEqualTo(ews.ItemSchema.Importance, ews.Importance.High);
  await read.Update();
  assert.equal(row.filterQuery, "importance eq 'high'");
  folder.SearchParameters.SearchFilter = new ews.SearchFilter.Exists(ews.EmailMessageSchema.From);
  assert.match((await failure(() => folder.Update())).message, /other messages/);
});

// --- conversations and junk ------------------------------------------------------------------------------------

const talk = () => {
  const made = start();
  const { graph } = made;
  const rows = [
    graph.addMessage({ subject: 'a', receivedDateTime: '2026-12-20T10:00:00Z', conversationId: 'CV-1_=' }), graph.addMessage({ subject: 'b', receivedDateTime: '2026-12-22T10:00:00Z', conversationId: 'CV-1_=' }),
    graph.addMessage({ subject: 'c', conversationId: 'CV-1_=' }, 'sentitems'), graph.addMessage({ subject: 'other' }),
  ];
  const where = (name) => [...graph.messages.values()].filter((m) => m.parentFolderId === `F-${name}=`).map((m) => m.subject).sort();
  const pair = (value = null) => [{ key: new ews.ConversationId('CV/1+='), value }];
  return { ...made, rows, where, pair, inbox: new FolderId(W.Inbox) };
};

test('the messages of a conversation are marked, flagged, copied, moved and deleted', async () => {
  const { graph, service, rows, where, pair, inbox } = talk();
  await service.SetReadStateForItemsInConversations(pair(), inbox, true);
  assert.deepEqual(rows.map((r) => r.isRead), [true, true, false, false]);
  const flag = new ews.Flag();
  flag.FlagStatus = ews.ItemFlagStatus.Flagged;
  await service.SetFlagStatusForItemsInConversations(pair(), inbox, flag);
  assert.deepEqual(rows.map((r) => r.flag.flagStatus), ['flagged', 'flagged', 'notFlagged', 'notFlagged']);
  await service.CopyItemsInConversations(pair(), inbox, new FolderId(W.ArchiveMsgFolderRoot)).then((r) => assert.match(r.Responses[0].ErrorMessage, /In-Place Archive/));
  await service.CopyItemsInConversations(pair(), inbox, new FolderId(W.Drafts));
  assert.deepEqual(where('drafts'), ['a', 'b']);
  // only what was there when the program looked
  await service.MoveItemsInConversations(pair(new ews.DateTime('2026-12-21T00:00:00Z')), inbox, new FolderId(W.JunkEmail));
  assert.deepEqual([where('junkemail'), where('inbox')], [['a'], ['b', 'other']]);
  await service.DeleteItemsInConversations(pair(), null, ews.DeleteMode.MoveToDeletedItems);
  assert.deepEqual([where('deleteditems'), where('sentitems'), where('inbox')], [['a', 'a', 'b', 'b', 'c'], [], ['other']]);
  const count = graph.requests.length;
  await service.DeleteItemsInConversations(pair(), null, ews.DeleteMode.MoveToDeletedItems);
  assert.equal(graph.requests.slice(count).filter((r) => r.method === 'POST').length, 0);
});

test('a message is reported as junk and comes back', async () => {
  const { graph, service, rows, where } = talk();
  const answer = await service.MarkAsJunk([new ews.ItemId(rows[3].id)], true, true);
  assert.deepEqual(where('junkemail'), ['other']);
  assert.equal(graph.reported.ReportAction, 'junk');
  const moved = answer.Responses[0].MovedItemId;
  assert.equal(moved.UniqueId.replace(/\//g, '-').replace(/\+/g, '_'), [...graph.messages.values()].find((m) => m.subject === 'other').id);
  await service.MarkAsJunk([moved], false, true);
  assert.deepEqual(where('junkemail'), []);
});

// --- user configurations, password ----------------------------------------------------------------------------------

test('a user configuration is saved, read, changed and deleted', async () => {
  const { graph, service } = start();
  const own = new ews.UserConfiguration(service);
  own.Dictionary._setItem('name', 'Smith & Co');
  own.Dictionary._setItem('count', 5);
  own.XmlData = Buffer.from('<a/>').toString('base64');
  await own.Save('MyApp', new FolderId(W.Inbox));
  const [row] = graph.configurations.get('F-inbox=');
  assert.equal(row.id, 'MyApp');
  assert.deepEqual(row.structuredData[0], { keyEntry: { type: 'string', values: ['name'] }, valueEntry: { type: 'string', values: ['Smith & Co'] } });
  const read = await ews.UserConfiguration.Bind(service, 'MyApp', new FolderId(W.Inbox), ews.UserConfigurationProperties.All);
  assert.equal(read.Dictionary._getItem('name'), 'Smith & Co');
  assert.equal(Number(read.Dictionary._getItem('count')), 5);
  assert.equal(Buffer.from(read.XmlData, 'base64').toString(), '<a/>');
  read.Dictionary._setItem('name', 'New');
  await read.Update();
  assert.equal(row.structuredData.length, 2);
  assert.equal(row.structuredData[0].valueEntry.values[0], 'New');
  await read.Delete();
  assert.equal(graph.configurations.get('F-inbox=').length, 0);
  assert.equal((await failure(() => ews.UserConfiguration.Bind(service, 'MyApp', new FolderId(W.Inbox), ews.UserConfigurationProperties.All))).code, 'ErrorItemNotFound');
});

test('the day a password expires', async () => {
  const { graph, service } = start();
  graph.users.push({ mail: 'me@example.com', userPrincipalName: 'me@example.com', lastPasswordChangeDateTime: '2026-12-01T00:00:00Z' });
  graph.domains['example.com'] = { passwordValidityPeriodInDays: 30 };
  assert.equal((await service.GetPasswordExpirationDate('me@example.com')).ToISOString().slice(0, 10), '2026-12-31');
  graph.users[0].passwordPolicies = 'DisablePasswordExpiration, DisableStrongPassword';
  assert.equal((await service.GetPasswordExpirationDate('me@example.com')).Year, 9999);
});

// --- push subscriptions ------------------------------------------------------------------------------------------------

test('a push subscription calls the address of the program until it is told to stop', async () => {
  const { graph, service } = start({ settings: { pollInterval: 5 } });
  const calls = [];
  let status = 'OK';
  graph.sites['listener.example.com'] = ({ headers, body }) => {
    calls.push({ headers, body });
    if (calls.length === 2) return new Response('busy', { status: 503 });
    return new Response(`<soap:Envelope><soap:Body><SendNotificationResult><SubscriptionStatus>${status}</SubscriptionStatus></SendNotificationResult></soap:Body></soap:Envelope>`);
  };
  const until = async (test) => { for (let n = 0; n < 400 && !test(); n += 1) await new Promise((r) => { setTimeout(r, 5); }); assert.ok(test()); };
  const subscription = await service.SubscribeToPushNotifications([new FolderId(W.Inbox)], new ews.Uri('https://listener.example.com/hook'), 5, null, ews.EventType.NewMail);
  await until(() => calls.length === 1);
  assert.match(calls[0].body, /<t:StatusEvent>/);
  assert.equal(calls[0].headers.authorization, undefined);
  graph.addMessage({ subject: 'new', receivedDateTime: new Date(Date.now() + 5000).toISOString() });
  await until(() => calls.length === 3); // the second was refused: the same event again
  assert.match(calls[2].body, new RegExp(`<t:SubscriptionId>${subscription.Id}</t:SubscriptionId>.*<t:NewMailEvent>`));
  assert.match(calls[1].body, /<t:NewMailEvent>/);
  status = 'Unsubscribe';
  graph.addMessage({ subject: 'last', receivedDateTime: new Date(Date.now() + 5000).toISOString() });
  await until(() => calls.length === 4);
  graph.addMessage({ subject: 'unseen', receivedDateTime: new Date(Date.now() + 5000).toISOString() });
  await new Promise((r) => { setTimeout(r, 60); });
  assert.equal(calls.length, 4);
});

// --- fields that Graph keeps as MAPI properties ---------------------------------------------------------------------

const mapi = (row, id) => ((row.singleValueExtendedProperties || []).concat(row.multiValueExtendedProperties || []).find((p) => p.id === id) || {}).value;
const COMMON = '{00062008-0000-0000-c000-000000000046} Id';

test('a contact keeps its other phones, file-as order, companies, mileage and anniversary', async () => {
  const { graph, service } = start();
  const c = new ews.Contact(service);
  c.GivenName = 'Ann';
  c.Surname = 'Lee';
  c.CompanyName = 'X';
  c.FileAsMapping = ews.FileAsMapping.CompanySurnameCommaGivenName;
  c.PhoneNumbers._setItem(ews.PhoneNumberKey.MobilePhone, '1');
  c.PhoneNumbers._setItem(ews.PhoneNumberKey.BusinessFax, '2');
  c.PhoneNumbers._setItem(ews.PhoneNumberKey.Pager, '3');
  c.Companies = new ews.StringList(['X', 'Y & Z']);
  c.Mileage = '12';
  c.WeddingAnniversary = new ews.DateTime('2020-05-06T00:00:00Z');
  c.PostalAddressIndex = ews.PhysicalAddressIndex.Home;
  await c.Save();
  const [row] = [...graph.contacts.values()];
  assert.equal(row.fileAs, 'X\r\nLee, Ann');
  assert.deepEqual([mapi(row, 'String 0x3A24'), mapi(row, 'String 0x3A21'), row.mobilePhone], ['2', '3', '1']);
  const read = await ews.Contact.Bind(service, c.Id);
  assert.equal(read.PhoneNumbers._getItem(ews.PhoneNumberKey.BusinessFax), '2');
  assert.equal(read.PhoneNumbers._getItem(ews.PhoneNumberKey.MobilePhone), '1');
  assert.equal(read.FileAsMapping, ews.FileAsMapping.CompanySurnameCommaGivenName);
  assert.equal(read.PostalAddressIndex, ews.PhysicalAddressIndex.Home);
  assert.deepEqual(all(read.Companies), ['X', 'Y & Z']);
  assert.equal(read.Mileage, '12');
  assert.equal(read.WeddingAnniversary.ToISOString().slice(0, 10), '2020-05-06');
  assert.equal(read.HasPicture, false);
  read.PhoneNumbers._setItem(ews.PhoneNumberKey.Pager, null);
  read.PhoneNumbers._setItem(ews.PhoneNumberKey.HomeFax, '9');
  read.FileAsMapping = ews.FileAsMapping.GivenNameSpaceSurname;
  await read.Update(ews.ConflictResolutionMode.AlwaysOverwrite);
  assert.deepEqual([mapi(row, 'String 0x3A24'), mapi(row, 'String 0x3A21') || '', mapi(row, 'String 0x3A25'), row.mobilePhone, row.fileAs], ['2', '', '9', '1', 'Ann Lee']);
});

test('the picture of a contact is set, read and replaced', async () => {
  const { graph, service } = start();
  const c = new ews.Contact(service);
  c.GivenName = 'Ann';
  const picture = (text) => Buffer.from(text).toString('base64');
  c.SetContactPicture(picture('one'), 'me.jpg');
  await c.Save();
  const [row] = [...graph.contacts.values()];
  assert.equal(graph.photos.get(row.id).toString(), 'one');
  const read = await ews.Contact.Bind(service, c.Id);
  assert.equal(read.HasPicture, true);
  const file = read.GetContactPictureAttachment();
  await file.Load();
  assert.equal(file.Base64Content, picture('one'));
  read.SetContactPicture(picture('two'), 'new.jpg');
  await read.Update(ews.ConflictResolutionMode.AlwaysOverwrite);
  assert.equal(graph.photos.get(row.id).toString(), 'two');
  const again = await ews.Contact.Bind(service, c.Id);
  again.RemoveContactPicture();
  await failure(() => again.Update(ews.ConflictResolutionMode.AlwaysOverwrite));
  assert.ok(graph.photos.has(row.id));
  const other = new ews.Contact(service);
  other.GivenName = 'Bob';
  other.Attachments.AddFileAttachment('a.txt', picture('a'));
  assert.match((await failure(() => other.Save())).message, /but its picture/);
  assert.equal(graph.contacts.size, 1);
});

test('tasks repeat and have files, small and large', async () => {
  const { graph, service } = start();
  const t = new ews.Task(service);
  t.Subject = 'Report';
  t.Recurrence = new ews.Recurrence.WeeklyPattern(new ews.DateTime('2026-12-28T00:00:00Z'), 2, [ews.DayOfTheWeek.Monday]);
  t.Attachments.AddFileAttachment('a.txt', Buffer.from('hello').toString('base64'));
  const large = Buffer.alloc(5000000, 7);
  t.Attachments.AddFileAttachment('b.bin', large.toString('base64'));
  await t.Save();
  const [row] = [...graph.tasks.values()];
  assert.deepEqual(row.recurrence.pattern, { type: 'weekly', interval: 2, daysOfWeek: ['monday'], firstDayOfWeek: 'sunday' });
  assert.equal(row.dueDateTime.dateTime, '2026-12-28T00:00:00');
  assert.deepEqual(row.files.map((f) => [f.name, f.size]), [['a.txt', 5], ['b.bin', 5000000]]);
  assert.ok(Buffer.from(row.files[1].contentBytes, 'base64').equals(large));
  row.singleValueExtendedProperties = [{ id: 'Integer {00062003-0000-0000-c000-000000000046} Id 0x8110', value: '90' }];
  const read = await ews.Task.Bind(service, t.Id);
  assert.equal(read.ActualWork, 90);
  assert.equal(read.StatusDescription, 'Not Started');
  assert.ok(read.Recurrence instanceof ews.Recurrence.WeeklyPattern);
  assert.equal(Number(read.Recurrence.Interval), 2);
  const [file] = all(read.Attachments);
  await file.Load();
  assert.equal(Buffer.from(file.Base64Content, 'base64').toString(), 'hello');
  read.Attachments.Remove(file);
  read.Recurrence = null;
  await read.Update(ews.ConflictResolutionMode.AlwaysOverwrite);
  assert.deepEqual(row.files.map((f) => f.name), ['b.bin']);
  assert.equal(row.recurrence, null);
  const regenerating = new ews.Task(service);
  regenerating.Subject = 'x';
  regenerating.Recurrence = new ews.Recurrence.DailyRegenerationPattern(new ews.DateTime('2026-12-28T00:00:00Z'), 1);
  assert.match((await failure(() => regenerating.Save())).message, /regenerating/);
});

test('an appointment tells its place in full, its folder and the meetings around it', async () => {
  const { graph, service } = start();
  const at = (h, more = {}) => graph.addEvent({ subject: `at ${h}`, start: { dateTime: `2026-12-24T${String(h).padStart(2, '0')}:00:00.0000000`, timeZone: 'UTC' }, end: { dateTime: `2026-12-24T${h + 1}:00:00.0000000`, timeZone: 'UTC' }, ...more });
  const main = at(10, { location: { displayName: 'Room', address: { city: 'Yerevan', countryOrRegion: 'AM' }, coordinates: { latitude: 40.2, longitude: 44.5 } } });
  at(11);
  at(9);
  at(10, { subject: 'over' });
  at(10, { subject: 'free', showAs: 'free' });
  at(13);
  const A = ews.AppointmentSchema;
  const props = new ews.PropertySet(ews.BasePropertySet.IdOnly, A.ConflictingMeetingCount, A.AdjacentMeetingCount, A.ConflictingMeetings, A.AdjacentMeetings, A.EnhancedLocation, A.ParentFolderId, A.AllowedResponseActions);
  const read = await ews.Appointment.Bind(service, new ews.ItemId(main.id), props);
  assert.deepEqual([read.ConflictingMeetingCount, read.AdjacentMeetingCount], [1, 2]);
  assert.deepEqual(all(read.ConflictingMeetings).map((m) => m.Subject), ['over']);
  assert.equal(read.EnhancedLocation.DisplayName, 'Room');
  assert.equal(read.EnhancedLocation.PersonaPostalAddress.City, 'Yerevan');
  assert.equal(read.EnhancedLocation.PersonaPostalAddress.Latitude, 40.2);
  assert.equal((await ews.Folder.Bind(service, read.ParentFolderId)).FolderClass, 'IPF.Appointment');
  assert.ok(read.AllowedResponseActions & ews.ResponseActions.Forward); // eslint-disable-line no-bitwise
});

test('a message tells its reminder, vote and flags; a request tells what it changes', async () => {
  const { graph, service } = start();
  const word = (n) => { const b = Buffer.alloc(4); b.writeUInt32LE(n); return b; };
  const short = (s) => Buffer.concat([Buffer.from([s.length]), Buffer.from(s)]);
  const wide = (s) => Buffer.concat([Buffer.from([s.length]), Buffer.from(s, 'utf16le')]);
  const option = (name, id) => Buffer.concat([word(4), short(name), short('IPM.Note'), short(''), short(name), word(0), Buffer.from([0]), word(0), word(1), word(2), word(2), word(id), word(-1 >>> 0)]);
  const verbs = Buffer.concat([Buffer.from([2, 1]), word(2), option('Yes', 1), option('No', 2), Buffer.from([4, 1]), wide('Yes'), wide('Yes'), wide('No'), wide('No')]).toString('base64');
  const row = graph.addMessage({ subject: 'Lunch?', singleValueExtendedProperties: [
    { id: `Binary ${COMMON} 0x8520`, value: verbs }, { id: `String ${COMMON} 0x8524`, value: 'Yes' }, { id: 'Integer 0x0E07', value: '34' },
    { id: 'Binary 0x3019', value: Buffer.from('33221100554477668899aabbccddeeff', 'hex').toString('base64') },
  ] });
  const E = ews.EmailMessageSchema;
  const props = new ews.PropertySet(ews.BasePropertySet.FirstClassProperties, E.VotingInformation, E.PolicyTag);
  const read = await ews.EmailMessage.Bind(service, new ews.ItemId(row.id), props);
  assert.deepEqual(read.VotingInformation.UserOptions.map((o) => o.DisplayName), ['Yes', 'No']);
  assert.equal(read.VotingInformation.VotingResponse, 'Yes');
  assert.deepEqual([read.IsFromMe, read.IsUnmodified, read.IsSubmitted, read.IsReminderSet], [true, true, false, false]);
  assert.equal(String(read.PolicyTag.RetentionId), '00112233-4455-6677-8899-aabbccddeeff');
  assert.ok(read.AllowedResponseActions & ews.ResponseActions.ReplyAll); // eslint-disable-line no-bitwise
  read.ReminderDueBy = new ews.DateTime('2026-12-25T09:00:00Z');
  read.IsReminderSet = true;
  await read.Update(ews.ConflictResolutionMode.AlwaysOverwrite);
  assert.equal(mapi(row, `SystemTime ${COMMON} 0x8502`), '2026-12-25T09:00:00Z');
  const again = await ews.EmailMessage.Bind(service, new ews.ItemId(row.id));
  assert.equal(again.IsReminderSet, true);
  assert.equal(again.ReminderDueBy.ToISOString(), '2026-12-25T09:00:00.000Z');

  const time = (h) => ({ dateTime: `2026-12-26T${h}:00:00.0000000`, timeZone: 'UTC' });
  const gone = graph.addMessage({ '@odata.type': '#microsoft.graph.eventMessageRequest', subject: 'Meet', meetingRequestType: 'fullUpdate', isOutOfDate: true, isDelegated: false, startDateTime: time(10), endDateTime: time(11) });
  const request = await ews.MeetingRequest.Bind(service, new ews.ItemId(gone.id));
  assert.equal(request.MeetingRequestType, ews.MeetingRequestType.FullUpdate);
  assert.deepEqual([request.IsOutOfDate, request.IsDelegated, request.HasBeenProcessed], [true, false, false]);
  assert.equal(request.Start.ToISOString(), '2026-12-26T10:00:00.000Z');
  const answer = graph.addMessage({ '@odata.type': '#microsoft.graph.eventMessageResponse', proposedNewTime: { start: time(12), end: time(13) }, singleValueExtendedProperties: [{ id: 'String 0x001A', value: 'IPM.Schedule.Meeting.Resp.Tent' }] });
  const response = await ews.MeetingResponse.Bind(service, new ews.ItemId(answer.id));
  assert.equal(response.ProposedStart.ToISOString(), '2026-12-26T12:00:00.000Z');
});

// --- copies and moves, grouping, text search, MIME --------------------------------------------------------------------

test('appointments and contacts are copied and moved whole, through export and import', async () => {
  const { graph, service } = start();
  graph.calendars.push({ id: 'CAL-two_', name: 'Two', isDefaultCalendar: false });
  graph.contactFolders.push({ id: 'CF-two_', displayName: 'Friends', parentFolderId: 'CON-main_' });
  const event = graph.addEvent({ subject: 'Mine' });
  const item = await ews.Appointment.Bind(service, new ews.ItemId(event.id));
  const copy = await item.Copy(new FolderId('CAL-two_'));
  assert.deepEqual([...graph.events.values()].map((e) => [e.subject, e.calendar]), [['Mine', 'CAL-main_'], ['Mine', 'CAL-two_']]);
  await item.Move(new FolderId('CAL-two_'));
  assert.deepEqual([...graph.events.values()].map((e) => e.calendar), ['CAL-two_', 'CAL-two_']);
  const back = await ews.Appointment.Bind(service, copy.Id);
  await back.Move(W.Calendar);
  assert.deepEqual([...graph.events.values()].map((e) => e.calendar).sort(), ['CAL-main_', 'CAL-two_']);

  const meeting = graph.addEvent({ subject: 'Meet', attendees: [{ type: 'required', emailAddress: { address: 'ann@example.com' } }] });
  const bound = await ews.Appointment.Bind(service, new ews.ItemId(meeting.id));
  assert.match((await failure(() => bound.Move(new FolderId('CAL-two_')))).message, /cancellation/);
  assert.equal(graph.events.size, 3);
  assert.deepEqual(graph.mailed, []);

  const contact = graph.addContact({ displayName: 'Cy' });
  const cy = await ews.Contact.Bind(service, new ews.ItemId(contact.id));
  await cy.Move(new FolderId('CF-two_'));
  assert.deepEqual([...graph.contacts.values()].map((c) => [c.displayName, c.parentFolderId]), [['Cy', 'CF-two_']]);

  // The import may have happened or not: the original stays, and the error says so.
  const [left] = [...graph.events.values()];
  graph.failures.push({ match: /importItem/, times: 1, status: 0 });
  const kept = await ews.Appointment.Bind(service, new ews.ItemId(left.id));
  assert.match((await failure(() => kept.Move(W.Calendar))).message, /may or may not/);
  assert.ok(graph.events.has(left.id));
});

test('a copy without the permission says which one is missing', async () => {
  const { graph, service } = start();
  const event = graph.addEvent({ subject: 'Mine' });
  graph.failures.push({ match: /exportItems/, times: 9, status: 403, code: 'ErrorAccessDenied' });
  const item = await ews.Appointment.Bind(service, new ews.ItemId(event.id));
  assert.match((await failure(() => item.Copy(W.Calendar))).message, /MailboxItem\.ImportExport/);
});

test('a task is moved to another list with its steps and files', async () => {
  const { graph, service } = start();
  const t = new ews.Task(service);
  t.Subject = 'Pack';
  t.Attachments.AddFileAttachment('a.txt', Buffer.from('hello').toString('base64'));
  await t.Save();
  const [row] = [...graph.tasks.values()];
  row.checklistItems = [{ id: 's', displayName: 'socks', isChecked: true }];
  const bound = await ews.Task.Bind(service, t.Id);
  await bound.Move(W.Tasks);
  const [made, ...none] = [...graph.tasks.values()];
  assert.equal(none.length, 0);
  assert.notEqual(made.id, row.id);
  assert.deepEqual([made.title, made.files[0].name, made.checklistItems[0].displayName, made.checklistItems[0].isChecked], ['Pack', 'a.txt', 'socks', true]);
});

test('messages come in groups, and from the first that fits a condition', async () => {
  const { graph, service } = start();
  [['a', 'ann', 1], ['b', 'bob', 2], ['c', 'Ann', 3], ['d', 'cy', 4]].forEach(([subject, who, day]) => graph.addMessage({ subject, from: { emailAddress: { address: `${who}@example.com` } }, receivedDateTime: `2026-12-0${day}T00:00:00Z` }));
  const S = ews.EmailMessageSchema;
  const view = new ews.ItemView(10);
  view.OrderBy.Add(S.DateTimeReceived, ews.SortDirection.Ascending);
  const grouped = await service.FindItems(W.Inbox, view, new ews.Grouping(S.From, ews.SortDirection.Descending, S.DateTimeReceived, ews.AggregateType.Maximum));
  assert.deepEqual(grouped.ItemGroups.map((g) => g.Items.map((i) => i.Subject)), [['d'], ['a', 'c'], ['b']]);
  assert.equal(grouped.TotalCount, 4);
  const seek = new ews.SeekToConditionItemView(new ews.SearchFilter.IsGreaterThanOrEqualTo(S.DateTimeReceived, new ews.DateTime('2026-12-02T00:00:00Z')), 2);
  seek.OrderBy.Add(S.DateTimeReceived, ews.SortDirection.Ascending);
  const page = await service.FindItems(W.Inbox, seek);
  assert.deepEqual(page.Items.map((i) => i.Subject), ['b', 'c']);
  assert.equal(page.TotalCount, 4);
});

test('a query string searches calendars and tasks', async () => {
  const { graph, service } = start();
  graph.addEvent({ subject: 'Budget review', location: { displayName: 'Room 5' }, body: { contentType: 'html', content: '<p>Numbers of <b>May</b></p>' } });
  graph.addEvent({ subject: 'Lunch', body: { contentType: 'html', content: 'no budget here' } });
  const find = async (query, folder = W.Calendar) => (await service.FindItems(folder, query, new ews.ItemView(10))).Items.map((i) => i.Subject);
  assert.deepEqual(await find('budget'), ['Budget review', 'Lunch']);
  assert.deepEqual(await find('subject:budget "of may"'), ['Budget review']);
  assert.deepEqual(await find('budget -location:room'), ['Lunch']);
  assert.match((await failure(() => find('a OR b'))).message, /SearchFilter/);
  const t = new ews.Task(service);
  t.Subject = 'Buy milk';
  await t.Save();
  assert.deepEqual(await find('milk', W.Tasks), ['Buy milk']);
  assert.deepEqual(await find('ilk', W.Tasks), []);
});

const mimeOf = (item) => Buffer.from(item.MimeContent.Content || item.MimeContent.content, 'base64').toString().replace(/\r\n /g, '');
const mimeOnly = () => new ews.PropertySet(ews.BasePropertySet.IdOnly, ews.ItemSchema.MimeContent);

test('an appointment gives its iCalendar and a contact its vCard', async () => {
  const { graph, service } = start();
  const event = graph.addEvent({
    subject: 'Sync; weekly, all', type: 'seriesMaster', start: { dateTime: '2026-12-22T14:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-22T15:00:00.0000000', timeZone: 'UTC' },
    originalStartTimeZone: 'Eastern Standard Time', body: { contentType: 'html', content: '<p>one</p><p>two</p>' }, attendees: [{ type: 'optional', emailAddress: { name: 'Ann "A"', address: 'ann@example.com' }, status: { response: 'accepted' } }],
    recurrence: { pattern: { type: 'relativeMonthly', interval: 2, daysOfWeek: ['tuesday'], index: 'last' }, range: { type: 'endDate', startDate: '2026-12-22', endDate: '2027-12-31', recurrenceTimeZone: 'Eastern Standard Time' } },
  });
  delete event.type;
  event.type = 'singleInstance'; // the record of a series is tested elsewhere
  const text = mimeOf(await ews.Appointment.Bind(service, new ews.ItemId(event.id), mimeOnly()));
  for (const line of ['SUMMARY:Sync\\; weekly\\, all', 'DTSTART;TZID=America/New_York:20261222T090000', 'RRULE:FREQ=MONTHLY;BYDAY=TU;BYSETPOS=-1;INTERVAL=2;UNTIL=20271231T140000Z', 'DESCRIPTION:one\\ntwo',
    'ATTENDEE;CN="Ann A";ROLE=OPT-PARTICIPANT;PARTSTAT=ACCEPTED;RSVP=TRUE:mailto:ann@example.com', 'BEGIN:DAYLIGHT', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU', 'TZOFFSETTO:-0400', 'TRIGGER;RELATED=START:-PT15M']) {
    assert.ok(text.includes(`${line}\r\n`), `${line}\n${text}`);
  }
  const day = graph.addEvent({ subject: 'Ж'.repeat(80), isAllDay: true, start: { dateTime: '2026-12-25T00:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-26T00:00:00.0000000', timeZone: 'UTC' } });
  const item = await ews.Appointment.Bind(service, new ews.ItemId(day.id), mimeOnly());
  assert.match(mimeOf(item), /DTSTART;VALUE=DATE:20261225\r\nDTEND;VALUE=DATE:20261226\r\n/);
  assert.ok(mimeOf(item).includes('Ж'.repeat(80)));
  const contact = graph.addContact({ displayName: 'Ann Lee', givenName: 'Ann', surname: 'Lee', emailAddresses: [{ address: 'ann@example.com' }], birthday: '1990-01-02T11:59:00Z', singleValueExtendedProperties: [{ id: 'String 0x3A24', value: '55' }] });
  const card = mimeOf(await ews.Contact.Bind(service, new ews.ItemId(contact.id), mimeOnly()));
  for (const line of ['N:Lee;Ann;;;', 'FN:Ann Lee', 'EMAIL;TYPE=INTERNET,PREF:ann@example.com', 'BDAY:1990-01-02', 'TEL;TYPE=WORK,FAX:55']) assert.ok(card.includes(`${line}\r\n`), `${line}\n${card}`);
});

test('an appointment is answered and forwarded as a message', async () => {
  const { graph, service } = start();
  const who = (address, type) => ({ type, emailAddress: { address, name: address.split('@')[0] } });
  graph.calendars[0].owner = { name: 'Me', address: 'me@example.com' };
  const event = graph.addEvent({ subject: 'Meet', isOrganizer: false, organizer: { emailAddress: { address: 'boss@example.com' } }, attendees: [who('me@example.com', 'required'), who('ann@example.com', 'required'), who('bob@example.com', 'optional')], body: { contentType: 'html', content: '<html><body>agenda</body></html>' } });
  const item = await ews.Appointment.Bind(service, new ews.ItemId(event.id));
  const reply = item.CreateReply(true);
  reply.BodyPrefix = new ews.MessageBody('Late');
  await reply.SendAndSaveCopy();
  const { message } = graph.sent[0];
  const to = (list) => list.map((r) => r.emailAddress.address);
  assert.equal(message.subject, 'RE: Meet');
  assert.deepEqual([to(message.toRecipients), to(message.ccRecipients)], [['boss@example.com', 'ann@example.com'], ['bob@example.com']]);
  assert.match(message.body.content, /Late[\s\S]*agenda/);
  const forward = item.CreateForward();
  forward.ToRecipients.Add(new ews.EmailAddress('cy@example.com'));
  const draft = await forward.Save();
  const row = graph.messages.get(draft.Id.UniqueId.replace(/\//g, '-').replace(/\+/g, '_')) || [...graph.messages.values()].find((m) => m.subject === 'FW: Meet');
  assert.equal(row.isDraft, true);
  assert.match(Buffer.from(graph.attachments.get(row.id)[0].contentBytes, 'base64').toString(), /BEGIN:VCALENDAR/);
});

// --- what an independent review of the code found ------------------------------------------------------------------

const at = (day, hour) => ({ dateTime: `2026-12-${day}T${hour}:00:00.0000000`, timeZone: 'UTC' });

test('a message goes from a shared mailbox to the own one, and stays a plain move under the own name', async () => {
  const { graph, service } = start();
  const row = graph.addMessage({ subject: 'Shared' });
  const [item] = (await service.FindItems(new FolderId(W.Inbox, new Mailbox('shared@example.com')), new ews.ItemView(1))).Items;
  const from = graph.requests.length;
  await item.Move(W.Drafts);
  const paths = graph.requests.slice(from).map((r) => `${r.method} ${r.path}`);
  assert.ok(paths.includes('POST /admin/exchange/mailboxes/MBX:me/createImportSession'), paths.join('\n'));
  assert.equal(paths.at(-1), `DELETE /users/shared@example.com/messages/${row.id}`);

  graph.users.push({ id: 'U1', mail: 'me@example.com', userPrincipalName: 'me@example.com' });
  graph.addMessage({ subject: 'Mine' });
  const mine = (await service.FindItems(W.Inbox, new ews.ItemView(9))).Items.find((i) => i.Subject === 'Mine');
  const then = graph.requests.length;
  await mine.Move(new FolderId(W.Drafts, me()));
  assert.ok(!graph.requests.slice(then).some((r) => /admin|DELETE/.test(`${r.method} ${r.path}`)));
});

test('a move to the default calendar by its id is not taken for another calendar of the same name', async () => {
  const { graph, service } = start();
  graph.calendars.push({ id: 'CAL-two_', name: graph.calendars[0].name, isDefaultCalendar: false });
  const event = graph.addEvent({ subject: 'Mine' }, 'CAL-two_');
  event.calendar = 'CAL-two_';
  const main = await ews.CalendarFolder.Bind(service, W.Calendar);
  await (await ews.Appointment.Bind(service, new ews.ItemId(event.id))).Move(main.Id);
  assert.deepEqual([...graph.events.values()].map((e) => e.calendar), ['CAL-main_']);
});

test('an answer to the import that went wrong says the copy may be there', async () => {
  const { graph, service } = start();
  const event = graph.addEvent({ subject: 'Mine' });
  const item = await ews.Appointment.Bind(service, new ews.ItemId(event.id));
  graph.failures.push({ match: /importItem/, times: 1, status: 503, code: 'x' });
  assert.match((await failure(() => item.Move(W.Calendar))).message, /may or may not/);
  assert.ok(graph.events.has(event.id));
});

test('a task whose Exchange fields a copy would lose stays where it is', async () => {
  const { graph, service } = start();
  const t = new ews.Task(service);
  t.Subject = 'x';
  await t.Save();
  const [row] = [...graph.tasks.values()];
  row.singleValueExtendedProperties = [{ id: 'Integer {00062003-0000-0000-c000-000000000046} Id 0x8110', value: '90' }];
  const bound = await ews.Task.Bind(service, t.Id);
  assert.match((await failure(() => bound.Move(W.Tasks))).message, /ActualWork/);
  assert.deepEqual([...graph.tasks.keys()], [row.id]);
});

test('new members of a contact group leave the ones that stay alone', async () => {
  const { graph, service } = start();
  const inner = new ews.ContactGroup(service);
  inner.DisplayName = 'Inner';
  await inner.Save();
  const group = new ews.ContactGroup(service);
  group.DisplayName = 'Team';
  group.Members.AddOneOff('Ann', 'ann@example.com');
  group.Members.AddContactGroup(inner.Id);
  await group.Save();
  const read = await ews.ContactGroup.Bind(service, group.Id);
  read.Members.Clear();
  read.Members.AddOneOff('Bob', 'bob@example.com');
  read.Members.AddContactGroup(inner.Id);
  await read.Update(ews.ConflictResolutionMode.AutoResolve);
  assert.deepEqual(graph.personal[1].members.map((m) => m.type).sort(), ['oneOff', 'privateDL']);
  assert.ok(graph.personal[1].members.some((m) => m.id === 'bob@example.com'));
});

test('refused delegates leave the delivery of meeting requests as it was', async () => {
  const { graph, service } = start();
  const user = aDelegate();
  user.Permissions.InboxFolderPermissionLevel = ews.DelegateFolderPermissionLevel.Reviewer;
  await service.AddDelegates(me(), ews.MeetingRequestsDeliveryScope.DelegatesOnly, [user]);
  assert.equal(graph.settings.delegateMeetingMessageDeliveryOptions, undefined);
});

test('a rule with a part ewsgraph does not know is not changed', async () => {
  const { graph, service } = start();
  graph.rules.push({ id: 'R1', displayName: 'New', sequence: 1, isEnabled: true, conditions: { subjectContains: ['a'], somethingNew: true }, exceptions: {}, actions: { delete: true } });
  const [rule] = [...(await service.GetInboxRules()).rules];
  rule.DisplayName = 'Other';
  assert.match((await failure(() => service.UpdateInboxRules([new ews.SetRuleOperation(rule)], true))).message, /does not know/);
  assert.equal(graph.rules[0].displayName, 'New');
});

test('a conversation of a shared mailbox is deleted into its own Deleted Items', async () => {
  const { graph, service } = start();
  graph.addMessage({ subject: 'a', conversationId: 'C1' });
  const inbox = new FolderId(W.Inbox, new Mailbox('shared@example.com'));
  await service.DeleteItemsInConversations([{ key: new ews.ConversationId('C1'), value: null }], inbox, ews.DeleteMode.MoveToDeletedItems);
  assert.equal([...graph.messages.values()][0].parentFolderId, 'F-deleteditems=');
  assert.ok(!graph.requests.some((r) => r.path.startsWith('/me/mailFolders/deleteditems')));
});

test('one failed sign-in does not end a push subscription', async () => {
  const { graph, service } = start({ settings: { pollInterval: 5 } });
  const calls = [];
  graph.sites['l.example.com'] = ({ body }) => { calls.push(body); return new Response('<SubscriptionStatus>OK</SubscriptionStatus>'); };
  const wait = async (test) => { for (let n = 0; n < 200 && !test(); n += 1) await new Promise((r) => { setTimeout(r, 10); }); assert.ok(test()); };
  await service.SubscribeToPushNotifications([new FolderId(W.Inbox)], new ews.Uri('https://l.example.com/h'), 5, null, ews.EventType.NewMail);
  await wait(() => calls.length);
  const { graph: client } = service.XHRApi.connection();
  const { token } = client;
  let failed = false;
  client.token = async (options) => { if (!failed) { failed = true; throw new TypeError('fetch failed'); } return token(options); };
  await wait(() => failed);
  graph.addMessage({ subject: 'new', receivedDateTime: new Date(Date.now() + 5000).toISOString() });
  await wait(() => calls.some((body) => body.includes('NewMailEvent')));
  assert.ok(!calls.some((body) => body.includes('ResponseClass="Error"')));
  graph.sites['l.example.com'] = () => new Response('<SubscriptionStatus>Unsubscribe</SubscriptionStatus>');
  graph.addMessage({ subject: 'last', receivedDateTime: new Date(Date.now() + 9000).toISOString() });
});

test('a query string takes punctuation, and a series does not conflict with itself', async () => {
  const { graph, service } = start();
  const master = graph.addEvent({ subject: 'Budget review', type: 'seriesMaster', start: at(24, 10), end: at(24, 11) });
  graph.addEvent({ subject: 'Own', type: 'occurrence', seriesMasterId: master.id, start: at(24, 10), end: at(24, 11) });
  for (const query of ['subject: budget', 'budget,', '+budget', 'budget - review']) {
    assert.equal((await service.FindItems(W.Calendar, query, new ews.ItemView(9))).Items.length, 1, query);
  }
  assert.match((await failure(() => service.FindItems(W.Calendar, 'subject:=budget', new ews.ItemView(9)))).message, /SearchFilter/);
  const A = ews.AppointmentSchema;
  const item = await ews.Appointment.Bind(service, new ews.ItemId(master.id), new ews.PropertySet(ews.BasePropertySet.IdOnly, A.ConflictingMeetingCount));
  assert.equal(item.ConflictingMeetingCount, 0);
});

test('groups are taken from the end too', async () => {
  const { graph, service } = start();
  [1, 2, 3, 4].forEach((n) => graph.addMessage({ subject: `m${n}`, receivedDateTime: `2026-12-0${n}T00:00:00Z` }));
  const S = ews.EmailMessageSchema;
  const view = new ews.ItemView(2, 0, ews.OffsetBasePoint.End);
  const found = await service.FindItems(W.Inbox, view, new ews.Grouping(S.Subject, ews.SortDirection.Ascending, S.DateTimeReceived, ews.AggregateType.Maximum));
  assert.deepEqual(found.ItemGroups.map((g) => g.Items.map((i) => i.Subject)), [['m3'], ['m4']]);
});

test('a search folder is renamed, and the class of the library itself stays as it was', async () => {
  const { graph, service } = start();
  const folder = new ews.SearchFolder(service);
  folder.DisplayName = 'Unread';
  folder.SearchParameters.SearchFilter = new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false);
  folder.SearchParameters.RootFolderIds.Add(W.Inbox);
  await folder.Save(W.SearchFolders);
  const read = await ews.SearchFolder.Bind(service, folder.Id);
  read.DisplayName = 'New name';
  await read.Update();
  const row = [...graph.folders.values()].find((f) => f.displayName === 'New name');
  assert.equal(row.filterQuery, 'isRead eq false');
  const { SearchFolderParameters } = require('ews-javascript-api/js/ComplexProperties/SearchFolderParameters');
  assert.throws(() => new SearchFolderParameters().Validate(), /Not implemented/);
});
