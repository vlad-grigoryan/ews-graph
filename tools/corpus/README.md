# Corpus: public exchangelib code against ewsgraph

The number behind "drop-in": how many public projects that use exchangelib with OAuth (Exchange
Online) use only names and calls that ewsgraph has, with nothing changed but the import.

```
python tools/corpus/fetch.py                     # the projects' *.py files at pinned commits, into .corpus/
PYTHONPATH=src python tools/corpus/check.py      # the check; --json FILE for everything, --all for false matches
```

`check.py` needs exchangelib installed (the `live` extra). The corpus is never imported or run: every
file is only parsed with `ast`. `.corpus/` is other people's code under their own licenses and stays
out of the repository.

## What is in it

`projects.json`: every repository GitHub code search found on 14.11.2026 for `OAuth2Credentials`,
`OAuth2AuthorizationCodeCredentials`, `O365InteractiveConfiguration` and `OAuth2LegacyCredentials`
(the exact queries are in the file), except exchangelib itself, vendored copies of exchangelib,
copies of a kept repository (a mail module 90% or more the same) and two offensive security tools.
That leaves 46 projects: scripts, integrations (Checkmk, Cortex XSOAR, Elastic, Pandora FMS,
Home Assistant, Robocorp), MCP servers and migration tools.

## How a project is judged

For each file that imports exchangelib or reaches an account's folders, `check.py` lists:

- imports ewsgraph lacks (the script stops at import), or has only as a placeholder that explains
  itself when used (`Credentials`, `Task`, `Room`...);
- attributes of exchangelib's public classes that ewsgraph lacks, refuses or cannot read;
- constructor keywords ewsgraph does not take;
- query fields and lookups ewsgraph cannot query.

Attributes are matched by name, without types, so `sock.close()` and `Path.resolve()` match too.
`review.json` holds a verdict, checked by hand against the source line, for every match:

- `false`: not exchangelib's;
- `other-path`: on a branch an Exchange Online user does not take, mostly username/password
  `Credentials` for on-premises Exchange next to an OAuth branch;
- `confirmed`: a real gap;
- `excluded`: the project does not run with exchangelib either.

A project passes when no match is confirmed or unreviewed. Passing is a static result, not a run.
Behaviour can still differ at runtime, for example ids, or fields Graph fills differently.

## Result, 21 December 2026

**34 of 45 projects pass** (one excluded for a syntax error). The updated check flags imports absent
from both libraries. This caught `from exchangelib import Item` in greeves89/AI-Employee. The
remote-email-filtering project uses `parts` on Exchange folders. The earlier review mistook these
for pathlib calls. Mail folders now implement the property.

The first run gave 10
(see below), the cheap fixes 21, item.headers, received_by and CalendarItem.uid, sensitivity 25, the
folder queries (SingleFolderQuerySet, find_folders(), FolderCollection.resolve()), CalendarItem.resources
and the id objects 27. ExtendedProperty (Item.register()) works since 15.11 and added none: each of
its 8 projects has other gaps too. The threading fields (in_reply_to, references, conversation_topic,
unique_body, webLink), the events' is_response_requested and is_online_meeting, rooms (Graph /places),
root.get_folder() and the GlobalObjectId filter (through iCalUId) brought 34. Tasks (Microsoft To Do),
`resolve_names`, `expand_dl`, inbox rules and `sync_items` / `sync_hierarchy` brought the November
count to 35. The following projects pass the revised check.
andylu1988/UniversalEmailCleaner, aws-samples/sample-smart-email-solution, azizmazrou/ews-mcp,
baszoetekouw/SurfChange (rooms not checked live: Graph /places does not show the test tenant's room
list), bennoloeffler/kim-hosting-test,
bohemtucsok/homeassistant-exchange-calendar, bougui505/misc, Checkmk/checkmk, gauravjuvekar/remote-email-filtering,
magenta-aps/osdatascanner, telekom-security/officerscript, vwt-digital/ews-mail-ingest,
DarrenRobinson500/riscentric, dimonb/calendar-sync, DusanPaal/ar_account_items_updater,
DusanPaal/ar_overdue_report, DusanPaal/email_attachments_downloader, DusanPaal/gl_bonus_reconciler,
edissyum/opencaptureformem, elastic/connectors, elastic/enterprise-search-microsoft-outlook-connector,
Iddorot/Scripts, indico/newdle, lanwench/PKExchange, Method-B-Ltd/snippets,
Moriz82/outlook-mcp, nirvana-devai/landing_nirvana, pandorafms/pandorafms, plabautvix/REPOAUTOMATION,
robocorp/rpaframework, TheDataJanit0r/scrapping_open_positions, TigerODM/TigerODM, UCL-ARC/rred-reports,
vwt-digital-solutions/fin-basware-int.

The cheap fixes: every exchangelib import path a script uses (`exchangelib.queryset`,
`.credentials`, `.winzone`, `.ewsdatetime`, `.properties.Mailbox`, `.folders.Messages`...), all 407
exchangelib exception names with their bases, exchangelib's folder classes for `isinstance()`,
`account.protocol.close()`, `only()` with fields the item reads itself (`attachments`,
`mime_content`, `text_body`), and `item.text_body`. Then `headers`, `received_by`, `uid` and
`sensitivity`. Every field read was checked against EWS on the test tenant: text_body for 30
messages and 72 events, headers and received_by for 30 messages, uid and sensitivity for 72 events
and occurrences.

Besides the `Item` import above, the other ten projects have the following gaps.

| Project | Gap |
| --- | --- |
| DusanPaal/ar_account_clearing, DusanPaal/claim_management | public folders (`public_folders_root`) |
| rmaugusto/exchange-migration, Hanybadawy80/Ansible | `export`/`upload` of items (FastTransfer) |
| USEPA/content-ingestion-services | the archive mailbox (`archive_root`) |
| UCL-MIRSG/azure-mail | creating a personal DistributionList |
| ErwSim/m365-tenant-migration | a new event with a UID of its own (`iCalUId` is read-only) |
| demisto/content, leifdenby/ewstui, quzhi1/EwsPlayground | EWS internals: own SOAP services, XML helpers, the session pool, `protocol.config` |

## First run, 14.11.2026 (before the cheap fixes)

**10 of 45 projects pass** (1 excluded: a syntax error in its own repository):
bennoloeffler/kim-hosting-test, dimonb/calendar-sync, elastic/connectors, lanwench/PKExchange,
Method-B-Ltd/snippets, pandorafms/pandorafms, TheDataJanit0r/scrapping_open_positions,
TigerODM/TigerODM, UCL-ARC/rred-reports, vwt-digital-solutions/fin-basware-int.

What stops the other 35 (a project can have several blockers):

| Projects | Gap | Kind |
| --- | --- | --- |
| 17 | imports from exchangelib paths ewsgraph lacks: `exchangelib.queryset`, `exchangelib.credentials`, `exchangelib.winzone`, `exchangelib.properties.Mailbox`/`Body`/`ConversationId`, `exchangelib.folders.Messages`/`SingleFolderQuerySet`, `exchangelib.items.Item`... | cheap |
| 11 | `item.text_body` | Graph: `Prefer: outlook.body-content-type="text"` |
| 10 | `only()` refuses `attachments`, `text_body`, `headers`, `received_by`, `unique_body`, though `item.attachments` works | cheap for attachments |
| 9 | exception classes missing from `ewsgraph.errors` (`AutoDiscoverFailed`, `ErrorNonExistentMailbox`, `ErrorMailboxStoreUnavailable`...) | cheap |
| 8 | `ExtendedProperty` / `Message.register()` | planned later |
| 5 | `account.protocol.close()` | cheap |
| 5 | `export`/`upload`, public folders | never on Graph |
| 3 each | `CalendarItem.uid`, `.sensitivity`, `.resources` | Graph has them |
| 2 each | `resolve_names`, rooms, `find_folders()`, `received_by`, `root.update_folder()`, `effective_rights` | mixed |
| 1 each | 42 more: fields not read yet (`headers`, `unique_body`, `item_class`...), folder helpers (`get_folder`, `get_default_folder`), exchangelib internals (sessions, XML, SOAP services) | mixed |

Estimated effect of the cheap fixes on the 45 (from the blockers above, not yet re-checked):

| After | Projects passing |
| --- | --- |
| now | 10 |
| + import paths and exception classes | 13 |
| + `account.protocol.close()` | 16 |
| + `text_body` | 18 |
| + `only()` for readable fields | 22 |
| + `uid`, `sensitivity`, `headers`, `received_by`, `in_reply_to`, `unique_body`, `is_online_meeting`, `resources`, `conversation_topic`, `item_class` | 26 |

Basic auth for on-premises Exchange (18 projects keep a `Credentials` branch) is not counted against
a project that has an OAuth branch: ewsgraph is for Exchange Online.
