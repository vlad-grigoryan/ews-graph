# Changelog

## 0.2.3 (24 December 2026)

- The README and the PyPI page now point to the Node.js package, ewsgraph on npm. The code has not
  changed since 0.2.2.

## 0.2.2 (21 December 2026)

- Reduced scanner false positives for unrelated email addresses and IMAP or COM clients.
- Added a regression test for both ambiguous attributes.

## 0.2.1 (21 December 2026)

- The scanner now reports imports such as `ServiceAccount` that are missing from both ewsgraph
  and the installed exchangelib. Check the original dependency version when reviewing these findings.
- Mail folders now expose `parts`, a list from the message folder root through the current folder.
  The string returned by `absolute` still includes the additional `/root` prefix.

## 0.2.0 (21 December 2026)

- Added the optional scan extra and `ewsgraph scan PATH` to review local Python code for
  potential migration issues. The scanner reports locations and supports JSON output.
- Exposed `Version` from `ewsgraph.configuration` for applications that import it there.

## 0.1.2 (4 December 2026)

- Attachment content and MIME downloads (`GET .../$value`) no longer return wrong bytes when Graph
  cuts the body short and ends it with its own error object, which happened once to a 10 MB
  attachment on our test tenant (HTTP 200, the first 1.9 MB of the file, then the error). The
  download is repeated, three times at most. A file attachment then reads its `contentBytes`
  instead; MIME raises `IncompleteDownloadError`, a `TransportError`.
- The PyPI page links the documentation (the exchangelib to Microsoft Graph migration guide), the
  changelog and the issue tracker; the README lists the migration guides.

## 0.1.1 (2 December 2026)

- The commercial license is now sold through Polar (https://polar.sh) as merchant of record, since
  Lemon Squeezy stops taking payments on 31 March 2027. `ewsgraph activate` and the 30-day check use
  Polar's license key API; the buy link in the warning and README points to Polar's checkout. Lemon
  Squeezy keys are no longer accepted (none were sold).
- `ewsgraph activate` checks that a key is an ewsgraph key before it uses up an activation.

## 0.1.0 (15 November 2026)

The first release: exchangelib's API on Microsoft Graph.

- Sign-in: `OAuth2Credentials` (client secret or certificate), `OAuth2AuthorizationCodeCredentials`,
  `OAuth2LegacyCredentials`, `O365InteractiveConfiguration`; `DELEGATE` and `IMPERSONATION`.
- Folders: the well-known folders, folder paths, `children`, `walk()`, `glob()`, `tree()`, folder
  create, move and delete, `SingleFolderQuerySet`, `FolderCollection.find_folders()`, exchangelib's
  folder classes.
- Queries: `filter()` with every lookup, `exclude()`, `Q`, `order_by()`, `only()`, `values()`,
  `values_list()`, slices, `count()`, `exists()`, `get()`, query strings.
- Messages: send, drafts, reply, forward, move, copy, delete, attachments of any size, MIME,
  `text_body`, `unique_body`, `headers`, `received_by`, threading fields.
- Calendar: events, recurring series and their occurrences, meeting responses, other calendars,
  free/busy, rooms and room lists.
- Contacts and contact folders; automatic replies; `ExtendedProperty`; bulk operations over Graph
  `$batch`.
- Tasks on Microsoft To Do (`account.tasks`, `Task`), name resolution (`resolve_names`), distribution
  list expansion (`expand_dl`), inbox rules (`account.rules`, `create_rule`, `set_rule`,
  `delete_rule`), and `sync_items` / `sync_hierarchy` on Graph delta queries.
- Ids in exchangelib's form, so stored ids keep working.
- Every exchangelib name, from the same modules, and all its exception classes.
- `ewsgraph doctor` checks an app registration; `ewsgraph activate` records a license.
