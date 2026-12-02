"""exchangelib's FolderQuerySet and SingleFolderQuerySet (exchangelib.folders.queryset): the subfolders
of folders, filtered.

    SingleFolderQuerySet(account=account, folder=account.root).get(id=folder_id)
    SingleFolderQuerySet(account=account, folder=DistinguishedFolderId(id="inbox")).resolve()
    SingleFolderQuerySet(account=account, folder=account.inbox).filter(name__startswith="Pro")

As in exchangelib:

- iteration gives the subfolders of every folder of the collection, the whole tree below by default
  (depth(SHALLOW): the children only), from walk() or children: one Graph request for the tree;
- get(id=...) reads that folder whatever its place in the tree (ErrorFolderNotFound if it does not
  exist), get(**lookups) the one subfolder that matches;
- resolve() of a SingleFolderQuerySet is the folder itself, read from Graph;
- only() is accepted: ewsgraph reads a folder's fields together anyway.

filter() takes keyword lookups on folder fields (name, total_count, unread_count, child_folder_count,
id, parent_folder_id): exact, iexact, contains, icontains, startswith, istartswith, in, not, exists,
gt, gte, lt, lte and range. They are checked here, on the folders Graph returned: mailFolders has no
$filter for most of them. Q objects are refused with the reason.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from ..errors import DoesNotExist, InvalidQuery, MultipleObjectsReturned, UnsupportedQuery
from ..properties import DistinguishedFolderId, FolderId

SHALLOW, DEEP, SOFT_DELETED = "Shallow", "Deep", "SoftDeleted"
FOLDER_TRAVERSAL_CHOICES = (SHALLOW, DEEP, SOFT_DELETED)
_LOOKUPS = {
    "exact",
    "iexact",
    "contains",
    "icontains",
    "startswith",
    "istartswith",
    "in",
    "not",
    "exists",
    "gt",
    "gte",
    "lt",
    "lte",
    "range",
}

__all__ = [
    "DEEP",
    "FOLDER_TRAVERSAL_CHOICES",
    "FolderQuerySet",
    "SHALLOW",
    "SOFT_DELETED",
    "SingleFolderQuerySet",
]


def as_folder(account: Any, folder: Any) -> Any:
    """An ewsgraph folder for what exchangelib code passes: a folder, a FolderId or a
    DistinguishedFolderId (by name, in the account's mailbox or another one)."""
    from . import Folder, WellKnownFolder

    if isinstance(folder, DistinguishedFolderId):
        address = getattr(folder.mailbox, "email_address", None) or folder.mailbox
        if isinstance(address, str) and address.lower() != account.primary_smtp_address.lower():
            from ..account import Account

            account = Account(address, config=account.config, access_type=account.access_type)
        name = folder.id.lower()
        if name in ("root", "msgfolderroot"):
            return account.root
        if name in ("calendar", "contacts"):
            return getattr(account, name)
        return WellKnownFolder(account, name)
    if isinstance(folder, FolderId):
        return Folder(account, str(folder))
    return folder


def _matches(value: Any, lookup: str, expected: Any) -> bool:
    """One folder value against a lookup (ids compare in EWS's form, whichever form is given)."""
    if lookup == "exists":
        return (value is not None) == bool(expected)
    if lookup == "not":
        return value != expected
    if lookup == "in":
        return value in expected
    if value is None:
        return expected is None and lookup == "exact"
    if lookup == "exact":
        return value == expected
    if lookup in ("iexact", "icontains", "istartswith"):
        value, expected = str(value).casefold(), str(expected).casefold()
        lookup = lookup[1:]
    if lookup == "iexact" or lookup == "exact":
        return value == expected
    if lookup == "contains":
        return expected in value
    if lookup == "startswith":
        return str(value).startswith(expected)
    if lookup == "range":
        low, high = expected
        return low <= value <= high
    return {
        "gt": value > expected,
        "gte": value >= expected,
        "lt": value < expected,
        "lte": value <= expected,
    }[lookup]


def _ews_ids(name: str, value: Any) -> Any:
    from .._ids import to_ews

    if name not in ("id", "parent_folder_id"):
        return value
    return [to_ews(v) for v in value] if isinstance(value, (list, tuple, set)) else to_ews(value)


class FolderQuerySet:
    """exchangelib's query over the subfolders of a FolderCollection (see the module docstring)."""

    def __init__(self, folder_collection: Any):
        from . import FolderCollection

        if not isinstance(folder_collection, FolderCollection):
            raise TypeError(f"'folder_collection' must be a FolderCollection, not {folder_collection!r}")
        self.folder_collection = folder_collection
        self._lookups: tuple[tuple[str, str, Any], ...] = ()
        self._depth: str | None = None
        self.only_fields: tuple[str, ...] | None = None

    def _copy(self, **changes: Any) -> FolderQuerySet:
        new = object.__new__(type(self))
        new.__dict__.update(self.__dict__, **changes)
        return new

    def all(self) -> FolderQuerySet:
        return self._copy()

    def only(self, *fields: str) -> FolderQuerySet:
        return self._copy(only_fields=fields)

    def depth(self, depth: str) -> FolderQuerySet:
        if depth == SOFT_DELETED:
            raise UnsupportedQuery(
                "depth(SOFT_DELETED) is not supported: Graph does not list soft-deleted folders",
                reason="Graph mailFolders has no soft-deleted traversal",
            )
        if depth not in (SHALLOW, DEEP):
            raise InvalidQuery(f"depth must be one of {FOLDER_TRAVERSAL_CHOICES}, not {depth!r}")
        return self._copy(_depth=depth)

    def filter(self, *args: Any, **kwargs: Any) -> FolderQuerySet:
        if args:
            raise UnsupportedQuery(
                "Q objects in a folder query are not supported by ewsgraph",
                reason="folder lookups are checked by ewsgraph, keyword by keyword",
                replacement="keyword lookups: filter(name__startswith='Pro')",
            )
        lookups = []
        for key, value in kwargs.items():
            name, _, lookup = key.partition("__")
            lookup = lookup or "exact"
            if lookup not in _LOOKUPS:
                raise InvalidQuery(f"Unknown lookup in {key!r}")
            lookups.append((name, lookup, value))
        return self._copy(_lookups=self._lookups + tuple(lookups))

    def exclude(self, *args: Any, **kwargs: Any) -> FolderQuerySet:
        raise UnsupportedQuery(
            "exclude() on a folder query is not supported by ewsgraph",
            reason="exchangelib's FolderQuerySet has no exclude() either",
            replacement="filter(name__not=...)",
        )

    def get(self, *args: Any, **kwargs: Any) -> Any:
        if not args and set(kwargs) in ({"id"}, {"id", "changekey"}):
            from . import Folder

            folders = {getattr(f, "account", None) for f in self.folder_collection.folders}
            account = folders.pop() if len(folders) == 1 else self.folder_collection.account
            folder = Folder(account, str(kwargs["id"]))
            folder.refresh()  # ErrorFolderNotFound if there is none, as in exchangelib
            return folder
        found = list(self.filter(*args, **kwargs) if (args or kwargs) else self.all())
        if not found:
            raise DoesNotExist("Could not find a child folder matching the query")
        if len(found) != 1:
            raise MultipleObjectsReturned(f"Expected result length 1, but got {found}")
        return found[0]

    def __iter__(self) -> Iterator[Any]:
        for folder in self.folder_collection.folders:
            if self._depth == SHALLOW or not hasattr(folder, "walk"):
                subfolders = folder.children
            else:
                subfolders = folder.walk()
            for sub in subfolders:
                if all(
                    _matches(getattr(sub, name, None), lookup, _ews_ids(name, value))
                    for name, lookup, value in self._lookups
                ):
                    yield sub


class SingleFolderQuerySet(FolderQuerySet):
    """exchangelib's FolderQuerySet over one folder; resolve() is that folder."""

    def __init__(self, account: Any, folder: Any):
        from . import FolderCollection

        super().__init__(FolderCollection(account=account, folders=[as_folder(account, folder)]))

    def resolve(self) -> Any:
        (folder,) = self.folder_collection.folders
        folder.refresh()
        return folder
