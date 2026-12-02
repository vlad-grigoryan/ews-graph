"""walk(), glob() and tree() on one snapshot of the mailbox's mail folder tree.

exchangelib loads the whole folder hierarchy once (FindFolder, deep traversal) and walks it in memory.
Graph has no deep traversal of childFolders, but ``GET mailFolders/delta`` lists every mail folder of
the mailbox with its parentFolderId, flat, in a few pages (two requests for a small mailbox, checked
on the test tenant 12.11.2026). _Hierarchy takes that listing once per call and answers children,
walk and glob from it, so ``account.root.walk()`` costs the same few requests however deep the tree.

Only mail folders: Graph's mailFolders resource leaves out calendars, contacts, tasks, notes and the
other non-mail folders that exchangelib's walk() also returns (exchangelib: 37 folders under
msg_folder_root on the test tenant, Graph: the 8 mail folders).
"""

from __future__ import annotations

from collections.abc import Iterator
from fnmatch import fnmatch
from typing import TYPE_CHECKING, Any

from ..contracts import GraphRequest

if TYPE_CHECKING:
    from . import BaseFolder

DELTA_PAGE_SIZE = 250  # Prefer: odata.maxpagesize; Graph may send smaller pages


class _Hierarchy:
    """The mail folder tree at one moment. Folder objects are made once per id, so parents link up."""

    def __init__(self, account: Any):
        from . import FOLDER_SELECT

        self.account = account
        request = GraphRequest(
            "GET",
            f"{account.mailbox_path}/mailFolders/delta",
            params={"$select": FOLDER_SELECT},
            headers={"Prefer": f"odata.maxpagesize={DELTA_PAGE_SIZE}"},
            mailbox=account.primary_smtp_address,
        )
        self.rows: dict[str, dict[str, Any]] = {}
        self._children: dict[Any, list[str]] = {}
        for row in account.transport.paginate(request):
            folder_id = row.get("id")
            if "@removed" in row or not isinstance(folder_id, str) or folder_id in self.rows:
                continue
            self.rows[folder_id] = row
            self._children.setdefault(row.get("parentFolderId"), []).append(folder_id)
        self._folders: dict[str, BaseFolder] = {}

    def children(self, folder: BaseFolder) -> list[BaseFolder]:
        """The child mail folders of `folder`, in Graph's order."""
        folder_id = folder._graph_id  # one GET for a well-known folder, once per folder object
        if folder_id is not None:
            self._folders.setdefault(folder_id, folder)
        return [self._folder(child, folder) for child in self._children.get(folder_id, ())]

    def _folder(self, folder_id: str, parent: BaseFolder) -> BaseFolder:
        from . import Folder

        folder = self._folders.get(folder_id)
        if folder is None:
            folder = Folder._from_graph(self.account, self.rows[folder_id], parent=parent)
            self._folders[folder_id] = folder
        return folder

    def check_exists(self, folder: BaseFolder) -> None:
        """ErrorFolderNotFound for a folder that is neither in the listing nor on the server (as
        exchangelib's walk() of a missing folder). msgfolderroot is never in the delta listing. A
        folder in the listing takes its metadata from there (no GET for its name)."""
        row = self.rows.get(folder._graph_id)
        if row is None:
            if not folder._is_msg_folder_root():
                folder._load()
        elif not folder._loaded:
            local = dict(folder._data) if folder._renamed else {}
            folder._data = {**row, **local}
            folder._loaded = True

    def walk(self, folder: BaseFolder) -> list[BaseFolder]:
        """Every folder below `folder`, depth first, each before its own subfolders (as EWS)."""
        found: list[BaseFolder] = []
        seen = {folder.id}
        stack: list[Iterator[BaseFolder]] = [iter(self.children(folder))]
        while stack:
            child = next(stack[-1], None)
            if child is None:
                stack.pop()
                continue
            if child.id in seen:  # never in practice; guards against a cycle in the listing
                continue
            seen.add(child.id)
            found.append(child)
            stack.append(iter(self.children(child)))
        return found

    def glob(self, folder: BaseFolder, pattern: str) -> Iterator[BaseFolder]:
        """exchangelib's Folder._glob() on this snapshot: "/" restarts at the root, ".." goes up,
        "**" matches at any depth, other parts are fnmatch patterns on the name, case-insensitive."""
        from . import _MSG_FOLDER_ROOT_NAMES

        head, slash, rest = pattern.partition("/")
        tail = rest if slash else None
        if head == "":
            yield from self.glob(folder.root, tail or "*")
        elif head == "..":
            parent = folder.parent
            if parent is None:
                raise ValueError("Already at top")
            yield from self.glob(parent, tail or "*")
        elif head == "**":
            for child in self.walk(folder):
                if fnmatch((child.name or "").lower(), (tail or "*").lower()):
                    yield child
        elif folder._is_msg_folder_root() and head.casefold() in _MSG_FOLDER_ROOT_NAMES:
            # exchangelib's root lies above "Top of Information Store"; ewsgraph's root is that folder
            if tail is None:
                yield folder
            else:
                yield from self.glob(folder, tail)
        else:
            for child in self.children(folder):
                if not fnmatch((child.name or "").lower(), head.lower()):
                    continue
                if tail is None:
                    yield child
                else:
                    yield from self.glob(child, tail)

    def tree(self, folder: BaseFolder) -> str:
        """exchangelib's Folder.tree(): the name, then the subfolders sorted by name, with box lines."""
        lines = [f"{folder.name}"]
        children = sorted(self.children(folder), key=lambda child: child.name or "")
        for i, child in enumerate(children, start=1):
            last = i == len(children)
            for j, node in enumerate(self.tree(child).split("\n"), start=1):
                if j == 1:
                    lines.append(("└── " if last else "├── ") + node)
                else:
                    lines.append(("    " if last else "│   ") + node)
        return "\n".join(lines).strip()
