"""exchangelib's folder classes (exchangelib.folders), for imports, type hints and isinstance().

exchangelib gives every folder it finds a class: a distinguished folder gets its own (Inbox,
DeletedItems, SyncIssues...), any other mail folder is Messages. Scripts test that while walking the
tree, ``if isinstance(folder, Messages)`` or ``if isinstance(folder, (SyncIssues, Conflicts))``.
ewsgraph's folders are WellKnownFolder and Folder objects; these classes answer isinstance() for them
as exchangelib's would:

- a distinguished class matches the folder Graph knows under that well-known name: account.inbox at
  once, a Folder found by walk() by its id (the ids of all well-known folders come in one $batch
  request per account, on the first such check);
- Messages matches every other mail folder, plus Sent Items and Outbox (subclasses of Messages in
  exchangelib), as in exchangelib 5.6, where Inbox is not a Messages;
- a class Graph has no mail folder for (Tasks, Notes, AllItems, Birthdays, archive mailbox folders...)
  matches nothing. So do the classes exchangelib picks by container class alone (RSSFeeds,
  ConversationSettings...): Graph v1.0 mail folders have no container class, so such a folder counts
  as Messages.

These classes are not created: account.inbox, account.root / "Name" or Folder(account, id) give
folders.
"""

from __future__ import annotations

from typing import Any

from .._planned import NEVER, refusal

# Graph's well-known mail folder names that exchangelib has a class for
_GRAPH_MAIL_NAMES = (
    "conflicts",
    "conversationhistory",
    "deleteditems",
    "drafts",
    "inbox",
    "junkemail",
    "localfailures",
    "msgfolderroot",
    "outbox",
    "recoverableitemsdeletions",
    "searchfolders",
    "sentitems",
    "serverfailures",
    "syncissues",
)
_MESSAGES_TOO = frozenset({"sentitems", "outbox"})  # exchangelib's SentItems and Outbox are Messages


def _distinguished_ids(account: Any) -> dict[str, str]:
    """{folder id: well-known name} of the account's well-known mail folders, fetched once."""
    cached = account.__dict__.get("_distinguished_folder_ids")
    if cached is None:
        from .._bulk import Op, run

        ops = [
            Op(
                "GET",
                f"{account.mailbox_path}/mailFolders/{name}?$select=id",
                permission="Mail.Read",
                done=lambda body: (body or {}).get("id"),
            )
            for name in _GRAPH_MAIL_NAMES
        ]
        results = run(account, ops)
        failed = [
            r for r in results if isinstance(r, BaseException) and not getattr(r, "status", None) == 404
        ]
        if failed:
            raise failed[0]
        cached = {r: name for r, name in zip(results, _GRAPH_MAIL_NAMES, strict=True) if isinstance(r, str)}
        account.__dict__["_distinguished_folder_ids"] = cached
    return cached


def _well_known_name(folder: Any) -> str | None:
    """The Graph well-known name of a mail folder, None for any other folder."""
    from . import BaseFolder, WellKnownFolder

    if isinstance(folder, WellKnownFolder):
        name = folder.well_known_name.lower()
        return name if name in _GRAPH_MAIL_NAMES else None
    if not isinstance(folder, BaseFolder) or folder._graph_id is None:
        return None
    return _distinguished_ids(folder.account).get(folder._graph_id)


class _FolderKind(type):
    def __instancecheck__(cls, obj: Any) -> bool:
        from . import BaseFolder

        if not isinstance(obj, BaseFolder):  # calendars and contact folders have their own classes
            return False
        matches = cls.__dict__.get("_matches")
        if matches is not None:
            return matches(obj)
        name = cls.DISTINGUISHED_FOLDER_ID
        return name in _GRAPH_MAIL_NAMES and _well_known_name(obj) == name


class _KnownFolder(metaclass=_FolderKind):
    DISTINGUISHED_FOLDER_ID: str | None = None
    CONTAINER_CLASS: str | None = None

    def __init__(self, *args: Any, **kwargs: Any):
        name = self.DISTINGUISHED_FOLDER_ID
        replacement = (
            f"WellKnownFolder(account, {name!r})"
            if name in _GRAPH_MAIL_NAMES
            else "account.root / 'Name', or Folder(account, folder_id)"
        )
        raise refusal(
            f"{type(self).__name__}()",
            NEVER,
            "ewsgraph's folders are WellKnownFolder and "
            "Folder objects; this class is for isinstance() and type hints.",
            replacement,
        )


def _kind(
    name: str, distinguished: str | None = None, container: str | None = None, base: type = _KnownFolder
) -> type:
    return _FolderKind(
        name,
        (base,),
        {
            "DISTINGUISHED_FOLDER_ID": distinguished,
            "CONTAINER_CLASS": container,
            "__module__": __name__,
            "__doc__": f"exchangelib's {name} folder class (see ewsgraph.folders.known).",
        },
    )


class Messages(_KnownFolder):
    """exchangelib's class of a mail folder that is not distinguished (and of Sent Items, Outbox)."""

    CONTAINER_CLASS = "IPF.Note"

    @staticmethod
    def _matches(folder: Any) -> bool:
        name = _well_known_name(folder)
        return name is None or name in _MESSAGES_TOO


# subclasses of Messages, matched by their own well-known name (_matches is looked up per class)
SentItems = _kind("SentItems", "sentitems", "IPF.Note", Messages)
Outbox = _kind("Outbox", "outbox", "IPF.Note", Messages)

# exchangelib 5.6.0's other folder classes: (name, distinguished folder id, container class)
_OTHERS = (
    ("AdminAuditLogs", "adminauditlogs", None),
    ("AllCategorizedItems", "allcategorizeditems", "IPF.Note"),
    ("AllContacts", "allcontacts", "IPF.Note"),
    ("AllItems", "allitems", "IPF"),
    ("AllPersonMetadata", "allpersonmetadata", "IPF.Note"),
    ("AllTodoTasks", None, "IPF.Task"),
    ("ApplicationData", None, "IPM.ApplicationData"),
    ("ArchiveDeletedItems", "archivedeleteditems", None),
    ("ArchiveInbox", "archiveinbox", None),
    ("ArchiveMsgFolderRoot", "archivemsgfolderroot", None),
    ("ArchiveRecoverableItemsDeletions", "archiverecoverableitemsdeletions", None),
    ("ArchiveRecoverableItemsPurges", "archiverecoverableitemspurges", None),
    ("ArchiveRecoverableItemsRoot", "archiverecoverableitemsroot", None),
    ("ArchiveRecoverableItemsVersions", "archiverecoverableitemsversions", None),
    ("ArchiveRoot", "archiveroot", None),
    ("Audits", None, None),
    ("Birthdays", None, "IPF.Appointment.Birthday"),
    ("CalendarLogging", None, None),
    ("CalendarSearchCache", None, "IPF.Appointment"),
    ("CommonViews", None, None),
    ("CompanyContacts", "companycontacts", "IPF.Contact.Company"),
    ("Conflicts", "conflicts", None),
    ("ConversationHistory", "conversationhistory", None),
    ("ConversationSettings", None, "IPF.Configuration"),
    ("CrawlerData", None, "IPF.StoreItem.CrawlerData"),
    ("DefaultFoldersChangeHistory", None, "IPM.DefaultFolderHistoryItem"),
    ("DeferredAction", None, None),
    ("DeletedItems", "deleteditems", "IPF.Note"),
    ("Directory", "directory", None),
    ("DlpPolicyEvaluation", "dlppolicyevaluation", "IPF.StoreItem.DlpPolicyEvaluation"),
    ("Drafts", "drafts", "IPF.Note"),
    ("EventCheckPoints", None, "IPF.StoreItem.EventCheckPoints"),
    ("ExchangeSyncData", None, None),
    ("ExternalContacts", None, "IPF.Contact"),
    ("Favorites", "favorites", "IPF.Note"),
    ("Files", None, "IPF.Files"),
    ("FolderMemberships", None, "IPF.Task"),
    ("FreeBusyCache", None, "IPF.StoreItem.FreeBusyCache"),
    ("FreebusyData", None, None),
    ("Friends", None, "IPF.Note"),
    ("FromFavoriteSenders", "fromfavoritesenders", "IPF.Note"),
    ("GALContacts", None, "IPF.Contact.GalContacts"),
    ("GraphAnalytics", None, "IPF.StoreItem.GraphAnalytics"),
    ("IMContactList", "imcontactlist", "IPF.Contact.MOC.ImContactList"),
    ("ImplicitContacts", None, "IPF.Contact"),
    ("Inbox", "inbox", "IPF.Note"),
    ("Inference", "inference", None),
    ("Journal", "journal", "IPF.Journal"),
    ("JunkEmail", "junkemail", "IPF.Note"),
    ("LocalFailures", "localfailures", None),
    ("Location", None, None),
    ("MailboxAssociations", None, None),
    ("MsgFolderRoot", "msgfolderroot", None),
    ("MyContacts", "mycontacts", "IPF.Note"),
    ("MyContactsExtended", None, "IPF.Note"),
    ("NonDeletableFolder", None, None),
    ("Notes", "notes", "IPF.StickyNote"),
    ("OneNotePagePreviews", "onenotepagepreviews", None),
    ("OrganizationalContacts", None, "IPF.Contact.OrganizationalContacts"),
    ("ParkedMessages", None, None),
    ("PassThroughSearchResults", None, "IPF.StoreItem.PassThroughSearchResults"),
    ("PdpProfileV2Secured", None, "IPF.StoreItem.PdpProfileSecured"),
    (
        "PeopleCentricConversationBuddies",
        "peoplecentricconversationbuddies",
        "IPF.Contact.PeopleCentricConversationBuddies",
    ),
    ("PeopleConnect", "peopleconnect", None),
    ("PersonMetadata", None, "IPF.Contact"),
    ("PublicFoldersRoot", "publicfoldersroot", None),
    ("QedcDefaultRetention", "qedcdefaultretention", None),
    ("QedcLongRetention", "qedclongretention", None),
    ("QedcMediumRetention", "qedcmediumretention", None),
    ("QedcShortRetention", "qedcshortretention", None),
    ("QuarantinedEmail", "quarantinedemail", None),
    ("QuarantinedEmailDefaultCategory", "quarantinedemaildefaultcategory", None),
    ("QuickContacts", "quickcontacts", "IPF.Contact.MOC.QuickContacts"),
    ("RSSFeeds", None, "IPF.Note.OutlookHomepage"),
    ("RecipientCache", "recipientcache", "IPF.Contact.RecipientCache"),
    ("RecoverableItemsDeletions", "recoverableitemsdeletions", None),
    ("RecoverableItemsPurges", "recoverableitemspurges", None),
    ("RecoverableItemsRoot", "recoverableitemsroot", None),
    ("RecoverableItemsSubstrateHolds", "recoverableitemssubstrateholds", None),
    ("RecoverableItemsVersions", "recoverableitemsversions", None),
    ("RecoveryPoints", None, "IPF.StoreItem.RecoveryPoints"),
    ("RelevantContacts", "relevantcontacts", "IPF.Note"),
    ("Reminders", None, "Outlook.Reminder"),
    ("Root", "root", None),
    ("Schedule", None, None),
    ("SearchFolders", "searchfolders", None),
    ("ServerFailures", "serverfailures", None),
    ("ShadowItems", None, "IPF.StoreItem.ShadowItems"),
    ("SharePointNotifications", "sharepointnotifications", None),
    ("Sharing", None, "IPF.Note"),
    ("ShortNotes", "shortnotes", None),
    ("Shortcuts", None, None),
    ("Signal", None, "IPF.StoreItem.Signal"),
    ("SkypeTeamsMessages", None, "IPF.SkypeTeams.Message"),
    ("SmsAndChatsSync", None, "IPF.SmsAndChatsSync"),
    ("SpoolerQueue", None, None),
    ("SubstrateContacts", None, "IPF.Contact"),
    ("SwssItems", None, "IPF.StoreItem.SwssItems"),
    ("SyncIssues", "syncissues", "IPF.Note"),
    ("System", None, None),
    ("System1", None, None),
    ("TemporarySaves", "temporarysaves", None),
    ("ToDoSearch", "todosearch", "IPF.Task"),
    ("UserCuratedContacts", "usercuratedcontacts", "IPF.Note"),
    ("VoiceMail", "voicemail", "IPF.Note.Microsoft.Voicemail"),
    ("Views", None, None),
    ("WorkingSet", None, None),
    ("WellknownFolder", None, None),
)

for _name, _distinguished, _container in _OTHERS:
    globals()[_name] = _kind(_name, _distinguished, _container)
del _name, _distinguished, _container


def _is_root(folder: Any) -> bool:
    from . import RootOfHierarchy

    return isinstance(folder, RootOfHierarchy)


# exchangelib's account.root is a Root; ewsgraph's is msgfolderroot (ewsgraph.folders.RootOfHierarchy)
Root._matches = staticmethod(_is_root)  # type: ignore[name-defined]  # noqa: F821

__all__ = ["Messages", "Outbox", "SentItems", *(row[0] for row in _OTHERS)]
