# ewsgraph

`ews-javascript-api` on Microsoft Graph. Change the import, keep the code.

EWS in Exchange Online is off by default since October 2026. An administrator can still allow it for
an app, but on 1 April 2027 Microsoft switches it off for good. ewsgraph runs `ews-javascript-api`
code on Microsoft Graph instead:

```diff
- const { ExchangeService, ExchangeVersion, OAuthCredentials, Uri, ... } = require('ews-javascript-api');
+ const { ExchangeService, ExchangeVersion, GraphCredentials, ... } = require('ewsgraph');
```

```js
const service = new ExchangeService(ExchangeVersion.Exchange2016);
service.Credentials = new GraphCredentials({ tenantId, clientId, clientSecret });
service.ImpersonatedUserId = new ImpersonatedUserId(ConnectingIdType.SmtpAddress, 'ann@example.com');

const unread = new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false);
const found = await service.FindItems(WellKnownFolderName.Inbox, unread, new ItemView(10));
for (const item of found.Items) console.log(item.DateTimeReceived.ToISOString(), item.Subject);

const message = new EmailMessage(service);
message.Subject = 'Report';
message.Body = new MessageBody(BodyType.HTML, '<p>Attached.</p>');
message.ToRecipients.Add('bob@example.com');
message.Attachments.AddFileAttachment('report.pdf', base64);
await message.SendAndSaveCopy();
```

```
npm install ewsgraph
```

Node.js 18.17 or newer, `require` and `import`, TypeScript types included (with `skipLibCheck`, which
the types of `ews-javascript-api` need).

For Python there is [ewsgraph on PyPI](https://pypi.org/project/ewsgraph/): the same idea for code
written with `exchangelib`. Install it with `pip install ewsgraph`, see
[its README](https://github.com/vlad-grigoryan/ews-graph#readme).

## How it works

ewsgraph installs `ews-javascript-api` 0.15.3 and gives you all of its classes. Only `ExchangeService`
and `AutodiscoverService` are its own: they take each request the library makes, do it through
Microsoft Graph, and answer in the form the library reads. Nothing is sent to an Exchange server.
`ews-javascript-api` itself, if your program also loads it, stays as it was.

## What works

| Area | ews-javascript-api |
| --- | --- |
| Reading | `FindItems`, `FindAppointments`, `Bind`, `Load`, `BindToItems`, `LoadPropertiesForItems`; property sets, HTML and text bodies, MIME content, headers, extended properties |
| Search | every `SearchFilter`, query strings, `OrderBy`, paging, `Grouping`, `SeekToConditionItemView` |
| Messages | `Save`, `Update`, `Send`, `SendAndSaveCopy`, `Reply`, `Forward`, `CreateReply`, `CreateForward`, `Move`, `Copy`, `Delete`; flags, reminders, reading votes and meeting requests |
| Attachments | files of any size and inline pictures; `GetAttachments`, `Remove`, `Clear`; reading attached items; files on tasks |
| Calendar | appointments, all-day events, recurring series with changed and deleted occurrences, `BindToOccurrence`, `BindToRecurringMaster`; `Accept`, `AcceptTentatively`, `Decline`, `CancelMeeting`, `CreateReply`, `CreateForward`; `Move` and `Copy` between calendars; conflicting and adjacent meetings; iCalendar in `MimeContent` |
| Contacts | create, read, update, delete, search (by e-mail address, phone and postal address too), `Move`, `Copy`; every phone, `FileAsMapping`, `SetContactPicture`; vCard in `MimeContent`; `ContactGroup` with its members |
| Tasks | create, read, update, delete, search, `Move`, `Copy`, recurrence (they are Microsoft To Do's) |
| Folders | `Bind`, `FindFolders`, `Save`, `Update`, `Move`, `Copy`, `Empty`, `Delete`, `MarkAllItemsAsRead`; `SearchFolder`; `Permissions` of calendars; extended properties of mail and contact folders |
| Rules and delegates | `GetInboxRules`, `UpdateInboxRules`; `GetDelegates`, `AddDelegates`, `UpdateDelegates`, `RemoveDelegates` for the calendar |
| Batches | `CreateItems`, `UpdateItems`, `MoveItems`, `CopyItems`, `DeleteItems` |
| Sync | `SyncFolderItems`, `SyncFolderHierarchy` |
| Notifications | `SubscribeToStreamingNotifications` with `StreamingSubscriptionConnection`, `SubscribeToPullNotifications`, `SubscribeToPushNotifications` |
| Conversations | `FindConversation`, `GetConversationItems`; moving, copying, deleting, flagging and marking whole conversations |
| People and rooms | `ResolveName`, `ExpandGroup`, `GetRoomLists`, `GetRooms`, `GetUserAvailability` with suggested times |
| Other | `GetUserOofSettings`, `SetUserOofSettings`, `UserConfiguration`, `MarkAsJunk`, `GetPasswordExpirationDate`, `ConvertId`, `GetServerTimeZones`, `AutodiscoverUrl`, `GetUserSettings` |

Item ids are EWS's own form, so ids your program stored keep working. Calendars are the exception:
their folder ids are Graph's.

What Graph has no answer for is refused with an error that says so, never skipped in silence.

**Not possible, because Microsoft Graph has no API for it:** public folders, the In-Place Archive,
permissions of mail, contact and task folders (and delegates for them), standing actions on
conversations (`EnableAlways...`), eDiscovery, retention tags (they can be read, not set), Office
add-ins of a mailbox, Unified Messaging, Exchange servers on premises, user names with passwords.

## What you still change

1. **The app registration.** Microsoft Graph permissions instead of `full_access_as_app` or
   `EWS.AccessAsUser.All`: `Mail.ReadWrite` and `Mail.Send`; `Calendars.ReadWrite`,
   `Contacts.ReadWrite`, `Tasks.ReadWrite.All`, `MailboxSettings.ReadWrite` (automatic replies),
   `Place.Read.All` (rooms), `User.Read.All` (`ResolveName`), `GroupMember.Read.All` (`ExpandGroup`) if
   you use them. For the less usual: `MailboxItem.ImportExport.All` and `User.Read.All` (`Move` and
   `Copy` of appointments and contacts), `MailboxConfigItem.ReadWrite` (`UserConfiguration`),
   `Domain.Read.All` (`GetPasswordExpirationDate`). An error about a missing permission names the one it needs.
2. **Sign-in.** One of:

   ```js
   new GraphCredentials({ tenantId, clientId, clientSecret });
   new GraphCredentials({ tenantId, clientId, certificate: { privateKey, thumbprintSha256 } });
   new GraphCredentials({ getToken: async (scope) => token });   // your own MSAL code
   service.Credentials = new ClientSecretCredential(...);        // anything from @azure/identity
   service.Credentials = new OAuthCredentials(token);            // a token for https://graph.microsoft.com/.default
   ```

3. **Whose mailbox.** An application must say it: `service.ImpersonatedUserId`, as with EWS, or
   `mailbox` in `GraphCredentials`. With a user's token it is the user's.

`ConfigureXHR` and `service.XHRApi` may stay in your code and do nothing. For a proxy, give your own
`fetch`: `service.GraphSettings = { fetch }`.

## Differences you may notice

- **Meetings.** Graph always writes to the attendees when an organizer creates, changes or deletes a
  meeting. `SendToNone` on a meeting with attendees is therefore refused before anything is written.
- **`Send()` of a saved draft**, or with attachments, which the library saves first: Graph always keeps a
  copy in Sent Items, so ewsgraph deletes that copy right after.
- **An answer that never came.** When Graph may have carried a request out, it is not repeated, so that
  nothing is mailed twice: the error says to check first.
- **Deleting.** Tasks are deleted for good (`HardDelete` only); `SoftDelete` is for messages.
- **Extended properties** can be set and changed, not removed. A task's `PercentComplete` can be 0 or 100.
- **Moving and copying appointments and contacts** goes through Exchange's own export and import, in the
  worldwide cloud only. The original of a moved item goes to Deleted Items once the copy is seen. A
  meeting cannot be moved by its organizer, only copied: deleting the original would mail cancellations.
- **A task** is written again in the other list, with its steps and files. One with a `PercentComplete`
  between 0 and 100, `ActualWork`, `TotalWork`, `Mileage` or `BillingInformation` that the copy would lose
  stays where it is, with an error.
- **Contact groups** are in the default Contacts folder only, have a name and members but no notes, and do
  not appear in `SyncFolderItems`. A contact's picture can be replaced, not removed.
- **`UserConfiguration`** uses the beta version of Graph, which Microsoft may change.
- **`MarkAsJunk`** reports the message to Microsoft too; the sender is not added to the blocked senders.
- **Push notifications** are sent to your address by your own program, in EWS's form, for as long as it runs.
  A push subscription cannot go on from a `Watermark`.
- **Notifications** are made by asking Graph for changes every 30 seconds
  (`service.GraphSettings = { pollInterval: 10000 }` for every 10). Your program needs no public address.
- **Sync states** and subscription ids made by EWS cannot go on: start with `null`.
- **Query strings** use Graph's search, which gives at most 1,000 results; a request beyond them is an error.
  In calendars and tasks, where Graph has none, ewsgraph looks for the words itself: `word`, `"a phrase"`,
  `-word`, `subject:word`.
- **Node.js 24 and newer** work. `ews-javascript-api` alone fails there on extended properties.
- **Text** is escaped for you. Text you escaped yourself, as `ews-javascript-api` needs, arrives as you
  meant it.

## How it is checked

By tests of every call in the table against a Graph kept in memory (`npm test`). What is known about
the real service comes from the [Python ewsgraph](https://pypi.org/project/ewsgraph/), which was
compared with EWS on a Microsoft 365 tenant. This Node.js package has not been run on a live tenant yet:
try it on a test mailbox before production. What the Python package does not have (rules, delegates,
contact groups, search folders, user configurations, moves of appointments, files on tasks) is written
from Microsoft's documentation alone.

## License

ewsgraph is source-available, not open source: it is licensed under the PolyForm Noncommercial License
1.0.0 (`LICENSE.md`), with an additional permission for work on open-source projects that depend on it
(`LICENSE-EXCEPTION.md`). It is free for personal and noncommercial use, for noncommercial
organizations, and for developing, testing and distributing such a project. Business use outside those
purposes needs a commercial license: https://sdsoftware.io/ewsgraph/. Copyright SD Software LLC.

The library never stops for lack of a license: it works the same and gives one `LicenseWarning` per
process, which says what to do.

```
npx ewsgraph activate --personal             # personal, noncommercial or open-source-project use: no key, no request
npx ewsgraph activate KEY --tenant TENANT    # a bought key, for the tenant your program signs in to
npx ewsgraph activate --status               # what is recorded
npx ewsgraph activate --deactivate           # free the activation for another tenant or machine
```

The record lives in the user's config folder, or where `EWSGRAPH_LICENSE_FILE` points (a container can
mount it). The Python package reads the same record. What reaches Polar (the merchant of record that
sells the license): at activation and every 30 days after, the key (and, if your license counts
activations, the tenant you give to `ewsgraph activate` and the activation id); with each request, what
any HTTPS request carries, such as your IP address. Nothing about mailboxes, messages or people. If you
gave the service your own `fetch`, the check uses it too. To silence the warning in Node.js 20.11 or
newer: `node --disable-warning=EWSGRAPH_LICENSE`.

`ews-javascript-api` is by Gautam Singh, under the MIT license, see `NOTICE`. ewsgraph is not affiliated
with or endorsed by Microsoft or the ews-javascript-api project. Microsoft, Exchange and Microsoft Graph
are trademarks of Microsoft Corporation; they name the services ewsgraph works with.
