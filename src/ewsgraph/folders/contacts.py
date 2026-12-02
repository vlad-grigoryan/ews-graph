"""account.contacts: the mailbox's default contacts folder, its subfolders, and the contacts in them.

Graph behaviour these rely on (checked on a tenant 14.11.2026):
- /contactFolders/contacts is the default folder (Graph takes the well-known name); its contacts are
  at /contactFolders/{id}/contacts, and /contacts lists the default folder only, as EWS does;
- $filter takes eq, ne, not(), startswith, contains, emailAddresses/any(a:a/address eq ...) and
  categories/any(c:c eq ...); $count and $search work;
- $orderby under a $filter follows the InefficientFilter rule of messages: the sorted field needs a
  condition of its own. ewsgraph adds one only where every contact meets it (displayName ge '', and
  the created / modified times): "surname ge ''" drops a contact without a surname, and Graph's
  "eq null" does not bring it back. Sorting a filtered query on another field is refused;
- folders made by a user (in Outlook or through Graph) are the default folder's children
  (/contactFolders) and can have their own (/childFolders); EWS lists them under account.contacts
  as well. EWS also lists Exchange's own hidden folders there (Companies, GAL Contacts, Recipient
  Cache, ...), which Graph does not return, so ``account.contacts.children`` has fewer folders
  than in exchangelib;
- a folder's permanentDelete removes it with its contacts; DELETE moves it to Deleted Items.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from .._ids import path_id, to_ews, to_graph
from ..constants import HARD_DELETE, MOVE_TO_DELETED_ITEMS, SOFT_DELETE
from ..contracts import GraphRequest
from ..errors import ErrorAccessDenied, ErrorFolderNotFound, MultipleObjectsReturned, UnsupportedFeature

__all__ = ["Contacts", "ContactsFolder"]

FOLDER_SELECT = "id,displayName,parentFolderId"
READ = "Contacts.Read"
WRITE = "Contacts.ReadWrite"


class ContactsFolder:
    """exchangelib's Contacts folder: ``account.contacts`` (the default one), a subfolder of it, or
    ``Contacts(parent=account.contacts, name=...)`` before save(). Items are Contact."""

    folder_class = "IPF.Contact"
    DISTINGUISHED_FOLDER_ID = "contacts"
    # QuerySource flags (ewsgraph.query): what Graph's /contacts takes, checked on a tenant 14.11.2026
    orderby_needs_filter = True
    odata_not = True
    odata_body = False  # the notes (personalNotes) are not a filterable body
    odata_list_exists = False  # categories/any() without a condition: not checked, so not sent
    odata_search = True

    def __init__(self, account: Any = None, folder_id: str | None = None, *, parent: Any = None,
                 name: str | None = None, **kwargs: Any):
        exchangelib_id = kwargs.pop("id", None)
        kwargs.pop("changekey", None)
        kwargs.pop("root", None)
        if kwargs:
            raise TypeError(f"Contacts() got unexpected keyword arguments: {', '.join(sorted(kwargs))}")
        if account is None:
            account = getattr(parent, "account", None)
        if account is None:
            raise ValueError("Contacts needs an account: Contacts(parent=account.contacts, name=...)")
        self.account = account
        self._folder_id = to_graph(folder_id or exchangelib_id)  # Graph's form inside (ewsgraph._ids)
        self._parent = parent
        self._default = self._folder_id is None and parent is None and name is None
        self._data: dict[str, Any] = {}
        self._saved_name: str | None = None
        self.item_sync_state: str | None = None  # set by sync_items() (ewsgraph._sync)
        self.folder_sync_state: str | None = None
        if name is not None:
            self._data["displayName"] = name

    def sync_items(self, sync_state: Any = None, only_fields: Any = None, ignore: Any = None,
                   max_changes_returned: Any = None, sync_scope: Any = None) -> Any:
        """exchangelib's sync_items() on Graph's contacts/delta (see ewsgraph._sync)."""
        from .._sync import sync_items

        return sync_items(self, sync_state or self.item_sync_state, only_fields, ignore, max_changes_returned,
                          sync_scope)

    def sync_hierarchy(self, sync_state: Any = None, only_fields: Any = None) -> Any:
        from .._sync import sync_hierarchy

        return sync_hierarchy(self, sync_state, only_fields)

    @classmethod
    def _from_graph(cls, account: Any, data: Mapping[str, Any], parent: Any) -> ContactsFolder:
        folder = cls(account, data["id"], parent=parent)
        folder._data = dict(data)
        folder._saved_name = data.get("displayName")
        return folder

    def __repr__(self) -> str:
        if self._default:
            return "ContactsFolder('contacts')"
        return f"ContactsFolder(id={self._folder_id!r}, name={self._data.get('displayName')!r})"

    def __str__(self) -> str:
        label = self._data.get("displayName") or ("contacts" if self._default else self._folder_id)
        return f"Contacts ({label})"

    def __eq__(self, other: Any) -> bool:
        if not isinstance(other, ContactsFolder) or other.account is not self.account:
            return NotImplemented
        if self._default or other._default:
            return self._default == other._default or self.id == other.id
        return self._folder_id is not None and self._folder_id == other._folder_id

    __hash__ = object.__hash__

    # --- QuerySource (ewsgraph.contracts) -------------------------------------------------------

    @property
    def transport(self):
        return self.account.transport

    @property
    def mailbox(self) -> str:
        return self.account.primary_smtp_address

    @property
    def item_model(self):
        from ..items import Contact

        return Contact

    @property
    def base_params(self) -> Mapping[str, str]:
        return {}

    @property
    def _path(self) -> str:
        if self._default:
            return f"{self.account.mailbox_path}/contactFolders/contacts"
        if self._folder_id is None:
            raise ValueError("This Contacts folder has no id because it was never saved: save() it first")
        return f"{self.account.mailbox_path}/contactFolders/{path_id(self._folder_id)}"

    @property
    def contacts_path(self) -> str:
        """Where this folder's contacts are listed and created."""
        return f"{self._path}/contacts"

    collection_path = contacts_path

    # --- folder data ----------------------------------------------------------------------------

    def _send(self, method: str, path: str, *, params: Any = None, json: Any = None, write: bool = False):
        try:
            return self.transport.send(GraphRequest(method, path, params=params or {}, json=json,
                                                    mailbox=self.mailbox))
        except ErrorAccessDenied as exc:
            from ..items._permissions import missing_permission

            raise missing_permission(exc, WRITE if write else READ, self.account) from exc

    def refresh(self) -> ContactsFolder:
        self._data = dict(self._send("GET", self._path, params={"$select": FOLDER_SELECT}).json or {})
        self._saved_name = self._data.get("displayName")
        return self

    def _load(self) -> None:
        if not self._data.get("id") and (self._default or self._folder_id):
            self.refresh()

    @property
    def id(self) -> str | None:
        """The id in EWS's form, as exchangelib gives it (ewsgraph._ids)."""
        if self._folder_id is not None:
            return to_ews(self._folder_id)
        if not self._default:
            return None
        self._load()
        return to_ews(self._data.get("id"))

    @property
    def changekey(self) -> None:
        return None

    @property
    def name(self) -> str | None:
        if "displayName" not in self._data:
            self._load()
        return self._data.get("displayName")

    @name.setter
    def name(self, value: str) -> None:
        self._data["displayName"] = value  # local until save(), as in exchangelib

    @property
    def parent(self):
        if self._default:
            return self.account.root
        return self._parent if self._parent is not None else self.account.contacts

    @property
    def root(self):
        return self.account.root

    @property
    def total_count(self) -> int:
        return self.all().count()

    @property
    def unread_count(self) -> None:
        return None  # contacts have no read state

    @property
    def child_folder_count(self) -> int:
        return len(self.children)

    # --- the folder tree ------------------------------------------------------------------------

    @property
    def children(self):
        from . import FolderCollection

        return FolderCollection(self.account, self._subfolders())

    def _subfolders(self, name: str | None = None) -> list[ContactsFolder]:
        if self._default:
            path = f"{self.account.mailbox_path}/contactFolders"
        else:
            path = f"{self._path}/childFolders"
        params = {"$select": FOLDER_SELECT, "$top": "100"}
        request = GraphRequest("GET", path, params=params, mailbox=self.mailbox)
        found = []
        for row in self.transport.paginate(request):
            if name is not None and (row.get("displayName") or "").casefold() != name.casefold():
                continue
            found.append(ContactsFolder._from_graph(self.account, row, parent=self))
        return found

    def _lookup(self, name: Any) -> list[Any]:
        if name == "..":
            return [self.parent]
        if name == ".":
            return [self]
        if not isinstance(name, str):
            raise TypeError(f"a folder name must be a str, not {type(name).__name__}")
        return self._subfolders(name)

    def __truediv__(self, other: str):
        matches = self._lookup(other)
        if not matches:
            raise ErrorFolderNotFound(f"No subfolder with name {other!r} in {self}", status=404)
        if len(matches) > 1:
            raise MultipleObjectsReturned(f"Expected result length 1, but got {matches}")
        return matches[0]

    def __floordiv__(self, other: str):
        return self / other

    # --- create, rename, delete -----------------------------------------------------------------

    def save(self, update_fields: Any = None) -> ContactsFolder:
        name = self._data.get("displayName")
        if self._default:
            raise UnsupportedFeature(
                "Renaming the default contacts folder is not supported: it is a distinguished folder.",
                reason="Exchange keeps the default Contacts folder's name.",
            )
        if not name:
            raise ValueError("A Contacts folder needs a name to be saved")
        if self._folder_id is None:
            parent = self._parent if self._parent is not None else self.account.contacts
            if not isinstance(parent, ContactsFolder):
                raise UnsupportedFeature(
                    "A Contacts folder can only be created under account.contacts or one of its subfolders.",
                    reason="Graph keeps contact folders in their own tree (/contactFolders).",
                    replacement="Contacts(parent=account.contacts, name=...)",
                )
            path = (f"{self.account.mailbox_path}/contactFolders" if parent._default
                    else f"{parent._path}/childFolders")
            data = self._send("POST", path, json={"displayName": name}, write=True).json or {}
            self._folder_id = data.get("id")
            self._parent = parent
            self._data = dict(data)
        elif name != self._saved_name:
            answer = self._send("PATCH", self._path, json={"displayName": name}, write=True)
            self._data.update(answer.json or {})
        self._saved_name = self._data.get("displayName")
        return self

    def delete(self, delete_type: str = HARD_DELETE) -> None:
        """HARD_DELETE (exchangelib's default): permanentDelete, with the folder's contacts.
        MOVE_TO_DELETED_ITEMS: Graph's DELETE. The default folder cannot be deleted."""
        if self._default:
            raise UnsupportedFeature(
                "Deleting the default contacts folder is not supported: Exchange does not allow it.",
                reason="The default Contacts folder is a distinguished folder.",
            )
        if self._folder_id is None:
            raise ValueError("This Contacts folder was never saved")
        if delete_type == HARD_DELETE:
            self._send("POST", f"{self._path}/permanentDelete", write=True)
        elif delete_type == MOVE_TO_DELETED_ITEMS:
            self._send("DELETE", self._path, write=True)
        elif delete_type == SOFT_DELETE:
            raise UnsupportedFeature(
                "Contacts.delete(delete_type=SOFT_DELETE) is not supported: Graph cannot put a folder in "
                "Recoverable Items.",
                replacement="delete() (HARD_DELETE) or delete(delete_type=MOVE_TO_DELETED_ITEMS)",
            )
        else:
            raise ValueError(
                f"delete_type must be HARD_DELETE, SOFT_DELETE or MOVE_TO_DELETED_ITEMS, not {delete_type!r}"
            )
        self._folder_id = None
        self._data.pop("id", None)

    # --- queries (the exchangelib folder API) ---------------------------------------------------

    def all(self):
        from ..query import QuerySet

        return QuerySet(self)

    def none(self):
        return self.all()[:0]

    def filter(self, *args: Any, **kwargs: Any):
        return self.all().filter(*args, **kwargs)

    def exclude(self, *args: Any, **kwargs: Any):
        return self.all().exclude(*args, **kwargs)

    def get(self, *args: Any, **kwargs: Any):
        return self.all().get(*args, **kwargs)

    def order_by(self, *fields: str):
        return self.all().order_by(*fields)

    def only(self, *fields: str):
        return self.all().only(*fields)

    def test_access(self) -> bool:
        self.all().exists()
        return True

    def people(self):
        raise UnsupportedFeature(
            "Contacts.people() is not supported: Graph has no personas (EWS FindPeople).",
            reason="Graph's /people is a relevance list built from mail and meetings, not the contacts "
            "folder's personas.",
            replacement="account.contacts.all()",
        )


Contacts = ContactsFolder  # exchangelib.folders.Contacts
