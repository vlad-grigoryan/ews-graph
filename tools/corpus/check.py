"""Static check of the corpus against ewsgraph: which exchangelib names and calls each project uses, and
whether ewsgraph has each of them.

    python tools/corpus/check.py [--cache .corpus] [--json out.json] [--all]

The corpus is never imported or run: every file is only parsed with ast. A project is checked in its
files that import exchangelib or reach an account's folders (``account.inbox`` and the like). For each
one the check lists:

- imports from exchangelib that ewsgraph lacks (the script stops at import), or has only as a
  placeholder that explains itself when created (``Room``, ``Credentials``...), when the script calls
  it (isinstance(), type hints and subclassing work);
- attribute names of exchangelib's public classes that ewsgraph lacks, refuses (UnsupportedFeature) or
  cannot read (UnsupportedField);
- keyword arguments of exchangelib constructors that ewsgraph's do not take;
- query fields and lookups (filter / exclude / get / Q / order_by / only / values / values_list) that
  ewsgraph cannot query.

An attribute is matched by its name only, without types, so the same name on another object matches
too. review.json holds the verdict on every match checked by hand: "false" (not exchangelib's),
"other-path" (on a path an Exchange Online user does not take, e.g. basic auth for on-premises) or
"confirmed". A project counts as passing when none of its matches is confirmed or unreviewed.
"""

from __future__ import annotations

import argparse
import ast
import importlib
import inspect
import json
import pkgutil
import re
import textwrap
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]

MISSING = object()
QUERY_METHODS = {"filter", "exclude", "get", "order_by", "only", "values", "values_list"}
FIELD_ARG_METHODS = {"order_by", "only", "values", "values_list"}
NOT_FIELDS = {"flat", "account", "folder", "id", "changekey"}
# a receiver that looks like an exchangelib folder or query, for query checks (Django has .filter too)
QUERY_RECEIVER = re.compile(
    r"inbox|calendar|contacts|sent|drafts|trash|junk|root|folder|walk\(|glob\(|children|account|\bqs\b|"
    r"\.all\(\)|\.filter\(|\.exclude\(|\.view\(|/",
    re.IGNORECASE,
)
# a file that works with an account even without importing exchangelib
ACCOUNT_USE = re.compile(
    r"\.(inbox|msg_folder_root|root|public_folders_root|archive_root|oof_settings|bulk_\w+|fetch)\b|"
    r"account\.(calendar|contacts|sent|drafts|trash|junk|protocol)\b",
)
# names of these ewsgraph classes count only on a receiver that matches (account.protocol.close(), not
# sock.close()); None: only on a name imported from exchangelib (Q.AND), never by the name alone
RECEIVERS = {
    "AccountProtocol": re.compile(r"protocol$"),
    "Q": None,
    "NoVerifyHTTPAdapter": None,
    "TLSClientAuth": None,
    "BaseProtocol": None,
    "OAuth2Credentials": re.compile(r"cred", re.IGNORECASE),
    "OAuth2AuthorizationCodeCredentials": re.compile(r"cred", re.IGNORECASE),
}
EXTRA_PROPERTIES = {
    "Mailbox",
    "Attendee",
    "ItemId",
    "ParentFolderId",
    "ConversationId",
    "CalendarEvent",
    "CalendarEventDetails",
    "FreeBusyView",
    "WorkingPeriod",
    "CompleteName",
    "Body",
    "HTMLBody",
    "Identity",
    "DLMailbox",
    "Room",
    "RoomList",
    "Member",
    "UID",
    "EmailAddress",
}


# --- what ewsgraph has ----------------------------------------------------------------------------


def _source_tree(obj: Any) -> ast.AST | None:
    try:
        return ast.parse(textwrap.dedent(inspect.getsource(obj)))
    except (OSError, TypeError, SyntaxError, IndentationError):
        return None


def refused(obj: Any) -> bool:
    """True when using obj raises before doing anything: a placeholder class or a method whose first
    statement (after a docstring and imports) is ``raise``."""
    from ewsgraph._planned import _Refused

    if isinstance(obj, type):
        if issubclass(obj, _Refused):
            return True
        init = obj.__dict__.get("__init__")
        return init is not None and refused(init)
    if isinstance(obj, property):
        obj = obj.fget
    obj = getattr(obj, "__func__", obj)
    if not callable(obj):
        return False
    tree = _source_tree(obj)
    if tree is None or not tree.body or not isinstance(tree.body[0], (ast.FunctionDef, ast.AsyncFunctionDef)):
        return False
    body = [
        s
        for s in tree.body[0].body
        if not (isinstance(s, ast.Expr) and isinstance(s.value, ast.Constant))
        and not isinstance(s, (ast.Import, ast.ImportFrom))
    ]
    return bool(body) and isinstance(body[0], ast.Raise)


def instance_names(cls: type) -> set[str]:
    """Attributes an instance gets: ``self.x = ...`` in the class's methods, slots, dataclass fields."""
    names: set[str] = set()
    for klass in cls.__mro__:
        if klass is object:
            continue
        names.update(getattr(klass, "__dataclass_fields__", {}) or {})
        names.update(
            f.name
            for f in klass.__dict__.get("FIELDS", ()) or ()
            if isinstance(getattr(f, "name", None), str)
        )
        slots = klass.__dict__.get("__slots__", ())
        names.update([slots] if isinstance(slots, str) else slots)
        tree = _source_tree(klass)
        if tree is None:
            continue
        for node in ast.walk(tree):
            targets = []
            if isinstance(node, ast.Assign):
                targets = node.targets
            elif isinstance(node, (ast.AnnAssign, ast.AugAssign)):
                targets = [node.target]
            for target in targets:
                for t in ast.walk(target):
                    if (
                        isinstance(t, ast.Attribute)
                        and isinstance(t.value, ast.Name)
                        and t.value.id == "self"
                    ):
                        names.add(t.attr)
    return names


class Ewsgraph:
    """Answers "does ewsgraph have this", for names, attributes, signatures and query fields."""

    NAMESPACES = (
        "ewsgraph",
        "ewsgraph.folders",
        "ewsgraph.items",
        "ewsgraph.attachments",
        "ewsgraph.properties",
        "ewsgraph.indexed_properties",
        "ewsgraph.query",
        "ewsgraph.settings",
        "ewsgraph.recurrence",
        "ewsgraph.protocol",
        "ewsgraph.fields",
    )

    def __init__(self) -> None:
        import ewsgraph.items as items
        from ewsgraph._planned import AccountProtocol
        from ewsgraph.folders import Folder, WellKnownFolder
        from ewsgraph.query import _LOOKUPS

        self.items = items
        self.lookups = set(_LOOKUPS)
        self.modules = [importlib.import_module(n) for n in self.NAMESPACES]
        self.folder_classes = [WellKnownFolder, Folder]
        self.protocol = AccountProtocol
        self._instance: dict[type, set[str]] = {}
        self.models = [items.Message, items.CalendarItem, items.Contact]
        # fields an item reads on first access: only("attachments") takes them (ewsgraph.query)
        from ewsgraph.items._on_access import fields_of

        self.read_on_access = {
            name
            for model in self.models
            for klass in model.__mro__
            for name in vars(klass).get("_READ_ON_ACCESS", {})
        } | {name for model in self.models for name in fields_of(model)}
        self.query_fields: set[str] = set()
        self.unsupported_fields: dict[str, str] = {}
        for model in self.models:
            fields, unsupported = items._spec(model._SPEC)
            self.query_fields.update(fields)
            for name, row in unsupported.items():
                self.unsupported_fields.setdefault(name, row["reason"])

    def module(self, exchangelib_module: str) -> Any:
        try:
            return importlib.import_module("ewsgraph" + exchangelib_module[len("exchangelib") :])
        except ImportError:
            return None

    def counterpart(self, cls: type) -> list[type]:
        import exchangelib.folders as xf
        import exchangelib.items as xi
        import exchangelib.protocol as xp

        if cls is xp.Protocol:
            return [self.protocol]
        for module in self.modules:
            found = getattr(module, cls.__name__, None)
            if isinstance(found, type):
                return [found]
        if issubclass(cls, xf.BaseFolder):
            return self.folder_classes
        if cls is xi.Item:
            return [self.items.Message]
        return []

    def has(self, cls: type, name: str) -> tuple[str, str | None]:
        """("ok", None) or (problem, detail) for name on an ewsgraph class."""
        raw = inspect.getattr_static(cls, name, MISSING)
        if raw is not MISSING:
            return ("refused", None) if refused(raw) else ("ok", None)
        if issubclass(cls, self.items._Item) and cls._SPEC:
            fields, unsupported = self.items._spec(cls._SPEC)
            if name in fields:
                return "ok", None
            if name in unsupported:
                return "unsupported field", unsupported[name]["reason"]
        if cls not in self._instance:
            self._instance[cls] = instance_names(cls)
        return ("ok", None) if name in self._instance[cls] else ("missing", None)


# --- what exchangelib has -------------------------------------------------------------------------


def exchangelib_classes() -> list[type]:
    import exchangelib

    wanted = (
        "exchangelib.folders",
        "exchangelib.items",
        "exchangelib.attachments",
        "exchangelib.queryset",
        "exchangelib.restriction",
        "exchangelib.protocol",
        "exchangelib.account",
        "exchangelib.configuration",
        "exchangelib.credentials",
        "exchangelib.ewsdatetime",
        "exchangelib.settings",
        "exchangelib.indexed_properties",
        "exchangelib.recurrence",
        "exchangelib.properties",
    )
    names = {m.name for m in pkgutil.walk_packages(exchangelib.__path__, "exchangelib.")}
    classes: dict[str, type] = {}
    for name in sorted(names | set(wanted)):
        if not name.startswith(wanted):
            continue
        module = importlib.import_module(name)
        for obj in vars(module).values():
            if not isinstance(obj, type) or not obj.__module__.startswith(wanted):
                continue
            if obj.__module__ == "exchangelib.properties" and obj.__name__ not in EXTRA_PROPERTIES:
                continue
            classes[f"{obj.__module__}.{obj.__qualname__}"] = obj
    return list(classes.values())


def exchangelib_names(cls: type) -> set[str]:
    names: set[str] = set()
    for klass in cls.__mro__:
        if not klass.__module__.startswith("exchangelib"):
            continue
        names.update(n for n in vars(klass) if not n.startswith("_"))
        for f in getattr(klass, "FIELDS", ()) or ():
            if getattr(f, "name", None):
                names.add(f.name)
    names.update(n for n in instance_names(cls) if not n.startswith("_"))
    return names


# --- the corpus -----------------------------------------------------------------------------------


@dataclass
class Match:
    kind: str  # import / attribute / argument / query
    name: str
    problem: str
    where: list[str] = field(default_factory=list)
    detail: str | None = None

    @property
    def key(self) -> str:
        return f"{self.kind}:{self.name}"


class Checker:
    def __init__(self) -> None:
        self.ews = Ewsgraph()
        self.owners: dict[str, list[type]] = defaultdict(list)
        for cls in exchangelib_classes():
            for name in exchangelib_names(cls):
                self.owners[name].append(cls)
        self._attr_cache: dict[str, tuple[str, str | None] | None] = {}
        self.extended: dict[str, tuple[str, int | None]] = {}  # the current project's registered properties
        self.folder_fields = {n for cls in self.ews.folder_classes for n in dir(cls) if not n.startswith("_")}
        import exchangelib.folders as xf
        import exchangelib.items as xi

        self.x_item_fields = {
            f.name for c in (xi.Message, xi.CalendarItem, xi.Contact, xi.Item) for f in c.FIELDS
        }
        self.x_folder_fields = {f.name for f in xf.Folder.FIELDS}

    # attribute by name only
    def attribute(self, name: str) -> list[tuple[str, str | None, type]] | None:
        """None when some ewsgraph counterpart of an exchangelib class with this name has it, else the
        problem on each counterpart (a placeholder class's own names are left to its import)."""
        if name in self._attr_cache:
            return self._attr_cache[name]
        owners = self.owners.get(name)
        result: list[tuple[str, str | None, type]] | None = None
        if owners and not name.startswith("_"):
            problems: list[tuple[str, str | None, type]] | None = []
            for cls in owners:
                for target in self.ews.counterpart(cls):
                    if refused(target):
                        continue
                    status = self.ews.has(target, name)
                    if status[0] == "ok":
                        problems = None
                        break
                    problems.append((f"{status[0]} on {target.__name__}", status[1], target))
                if problems is None:
                    break
            result = problems or None
        self._attr_cache[name] = result
        return result

    def resolve(self, dotted: str) -> tuple[Any, Any]:
        """(exchangelib object, ewsgraph object or MISSING) for 'exchangelib.mod.Name'."""
        parts = dotted.split(".")
        for cut in range(len(parts), 0, -1):
            module = ".".join(parts[:cut])
            try:
                x_obj: Any = importlib.import_module(module)
            except ImportError:
                continue
            g_obj: Any = self.ews.module(module)
            if g_obj is None:
                g_obj = MISSING
            for part in parts[cut:]:
                x_obj = getattr(x_obj, part, None)
                g_obj = MISSING if g_obj is MISSING else getattr(g_obj, part, MISSING)
            return x_obj, g_obj
        return None, MISSING

    def query_field(self, name: str) -> tuple[str, str | None] | None:
        base, _, lookup = name.partition("__")
        if base in NOT_FIELDS or not base:
            return None
        if lookup and lookup.split("__")[-1] not in self.ews.lookups | {"not"} and base in self.x_item_fields:
            return f"lookup __{lookup} not queryable", None
        if base in self.ews.query_fields:
            return None
        if base in self.ews.unsupported_fields:
            return "field not queryable", self.ews.unsupported_fields[base]
        if base in self.x_folder_fields:
            return None if base in self.folder_fields else ("folder field missing", None)
        if base in self.x_item_fields:
            return "field missing", None
        return None  # not an exchangelib field: another library's query

    def check_file(self, path: Path, rel: str, matches: dict[str, Match]) -> bool:
        text = path.read_text(encoding="utf-8", errors="replace")
        imports_exchangelib = re.search(r"^\s*(from|import)\s+exchangelib", text, re.M) is not None
        if not imports_exchangelib and not ACCOUNT_USE.search(text):
            return False
        try:
            tree = ast.parse(text)
        except SyntaxError:
            add(matches, Match("file", rel, "not Python 3"), f"{rel}")
            return True
        bound: dict[str, str] = {}  # local name -> exchangelib dotted name
        for node in ast.walk(tree):
            if (
                isinstance(node, ast.ImportFrom)
                and node.module
                and node.module.split(".")[0] == "exchangelib"
            ):
                for alias in node.names:
                    if alias.name == "*":
                        continue
                    bound[alias.asname or alias.name] = f"{node.module}.{alias.name}"
                    self.check_import(
                        f"{node.module}.{alias.name}",
                        rel,
                        node.lineno,
                        matches,
                        tree,
                        alias.asname or alias.name,
                    )
            elif isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name.split(".")[0] == "exchangelib":
                        bound[alias.asname or alias.name.split(".")[0]] = (
                            alias.name if alias.asname else "exchangelib"
                        )
                        if self.ews.module(alias.name) is None:
                            add(
                                matches, Match("import", alias.name, "module missing"), f"{rel}:{node.lineno}"
                            )
        for node in ast.walk(tree):
            where = f"{rel}:{getattr(node, 'lineno', 0)}"
            if isinstance(node, ast.Attribute):
                self.check_attribute(node, bound, where, matches)
            elif isinstance(node, ast.Call):
                self.check_call(node, bound, where, matches)
        return True

    def check_import(
        self, dotted: str, rel: str, line: int, matches: dict[str, Match], tree: ast.AST, local: str
    ) -> None:
        x_obj, g_obj = self.resolve(dotted)
        where = f"{rel}:{line}"
        if x_obj is None:
            return  # exchangelib lacks it too (``from exchangelib import Item``): it fails the same way
        if g_obj is MISSING:
            module = dotted.rsplit(".", 1)[0]
            problem = "module missing" if self.ews.module(module) is None else "name missing"
            add(matches, Match("import", dotted, problem), where)
        elif refused(g_obj) and any(  # called: isinstance(), type hints and subclassing work
            isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id == local
            for n in ast.walk(tree)
        ):
            add(matches, Match("import", dotted, "placeholder (raises when used)"), where)

    def check_attribute(
        self, node: ast.Attribute, bound: dict[str, str], where: str, matches: dict[str, Match]
    ) -> None:
        base = node.value
        if isinstance(base, ast.Name) and base.id in ("self", "cls"):
            return
        if isinstance(base, ast.Name) and base.id in bound:
            dotted = f"{bound[base.id]}.{node.attr}"
            x_obj, g_obj = self.resolve(dotted)
            if x_obj is None:
                return  # not exchangelib's either
            if g_obj is MISSING:
                add(matches, Match("attribute", dotted, "missing"), where)
            elif refused(g_obj):
                add(matches, Match("attribute", dotted, "refused"), where)
            return
        problems = self.attribute(node.attr)
        if not problems:
            return
        receiver = ast.unparse(base)
        for problem, detail, target in problems:
            hint = RECEIVERS.get(target.__name__, MISSING)
            if hint is None or (hint is not MISSING and not hint.search(receiver)):
                continue
            if isinstance(node.ctx, ast.Store) and problem.startswith("missing"):
                return  # setting an attribute ewsgraph does not read: harmless
            add(matches, Match("attribute", node.attr, problem, detail=detail), where)
            return

    def check_call(
        self, node: ast.Call, bound: dict[str, str], where: str, matches: dict[str, Match]
    ) -> None:
        func = node.func
        dotted = None
        if isinstance(func, ast.Name) and func.id in bound:
            dotted = bound[func.id]
        elif isinstance(func, ast.Attribute) and isinstance(func.value, ast.Name) and func.value.id in bound:
            dotted = f"{bound[func.value.id]}.{func.attr}"
        if dotted:
            self.check_signature(dotted, node, where, matches)
            if dotted.endswith(".Q"):
                for kw in node.keywords:
                    if kw.arg:
                        self.check_query(kw.arg, where, matches)
            return
        if isinstance(func, ast.Attribute) and func.attr in QUERY_METHODS:
            receiver = ast.unparse(func.value)
            if not QUERY_RECEIVER.search(receiver):
                return
            for kw in node.keywords:
                if kw.arg:
                    self.check_query(kw.arg, where, matches)
            if func.attr in FIELD_ARG_METHODS:
                for arg in node.args:
                    if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
                        # only() / values() take a field the item reads itself; order_by() does not
                        self.check_query(arg.value.lstrip("-"), where, matches, read=func.attr != "order_by")

    def check_query(self, name: str, where: str, matches: dict[str, Match], read: bool = False) -> None:
        if read and name in self.ews.read_on_access:
            return
        base = name.partition("__")[0]
        if base in self.extended:
            kind, tag = self.extended[base]
            if not read and kind != "String" and not (kind == "Integer" and tag == 0x1090):
                add(matches, Match("query", name, f"extended property of type {kind} not filterable"), where)
            return
        status = self.query_field(name)
        if status:
            add(matches, Match("query", name, status[0], detail=status[1]), where)

    def _read_only_here(self, x_cls: Any, g_cls: type, name: str) -> bool:
        """A field exchangelib saves on create and ewsgraph only reads (CalendarItem(uid=...))."""
        try:
            ours = g_cls.get_field(name)
        except Exception:
            return False
        theirs = next((f for f in getattr(x_cls, "FIELDS", ()) if getattr(f, "name", None) == name), None)
        return bool(ours.read_only) and theirs is not None and not getattr(theirs, "is_read_only", False)

    def check_signature(self, dotted: str, node: ast.Call, where: str, matches: dict[str, Match]) -> None:
        x_obj, g_obj = self.resolve(dotted)
        if g_obj is MISSING or x_obj is None or not callable(g_obj) or refused(g_obj):
            return
        names = [kw.arg for kw in node.keywords if kw.arg]
        if isinstance(g_obj, type) and issubclass(g_obj, self.ews.items._Item):
            for name in names:
                if name in NOT_FIELDS:
                    continue
                status = self.ews.has(g_obj, name)
                if status[0] == "ok" and self._read_only_here(x_obj, g_obj, name):
                    status = ("read-only in ewsgraph", "exchangelib saves it, ewsgraph cannot")
                if status[0] != "ok":
                    add(
                        matches,
                        Match("argument", f"{g_obj.__name__}({name}=)", status[0], detail=status[1]),
                        where,
                    )
            return
        try:
            signature = inspect.signature(g_obj)
        except (TypeError, ValueError):
            return
        if any(p.kind is p.VAR_KEYWORD for p in signature.parameters.values()):
            names = []
        positional = 0 if any(isinstance(a, ast.Starred) for a in node.args) else len(node.args)
        try:
            signature.bind_partial(*([None] * positional), **{n: None for n in names})
        except TypeError as exc:
            add(
                matches,
                Match("argument", f"{dotted.rsplit('.', 1)[-1]}()", "signature", detail=str(exc)),
                where,
            )


def add(matches: dict[str, Match], match: Match, where: str) -> None:
    kept = matches.setdefault(match.key, match)
    if where not in kept.where:
        kept.where.append(where)


SKIP_DIR = re.compile(r"(^|/)(tests?|testing|docs?)/")
TEST_NAME = re.compile(r"(^|/)(test_[^/]*|[^/]*_test|conftest)\.py$")
UNIT_TEST = re.compile(r"^\s*(import|from)\s+(pytest|unittest)\b", re.M)


def skipped(path: Path, rel: str) -> bool:
    """Unit tests are not the project's use of exchangelib; a script named *_test.py without a test
    framework is (riscentric's email_microsoft_test.py sends mail)."""
    if SKIP_DIR.search(rel):
        return True
    return bool(TEST_NAME.search(rel)) and bool(UNIT_TEST.search(path.read_text(errors="replace")))


def registered_properties(paths: list[Path]) -> dict[str, tuple[str, int | None]]:
    """{name: (property_type, property_tag)} of the ExtendedProperty subclasses a project registers
    (``Message.register("flag", Flag)``), across its files: Graph filters only some of them."""
    classes: dict[str, tuple[str, int | None]] = {"Flag": ("Integer", 0x1090), "ExternId": ("String", None)}
    calls: list[tuple[str, str]] = []
    for path in paths:
        try:
            tree = ast.parse(path.read_text(encoding="utf-8", errors="replace"))
        except SyntaxError:
            continue
        for node in ast.walk(tree):
            if isinstance(node, ast.ClassDef) and any(
                (isinstance(b, ast.Name) and b.id == "ExtendedProperty")
                or (isinstance(b, ast.Attribute) and b.attr == "ExtendedProperty")
                for b in node.bases
            ):
                attrs = {}
                for stmt in node.body:
                    if isinstance(stmt, ast.Assign) and isinstance(stmt.value, ast.Constant):
                        for target in stmt.targets:
                            if isinstance(target, ast.Name):
                                attrs[target.id] = stmt.value.value
                tag = attrs.get("property_tag")
                tag = int(tag, 16) if isinstance(tag, str) else tag
                classes[node.name] = (str(attrs.get("property_type", "")), tag)
            elif (
                isinstance(node, ast.Call)
                and isinstance(node.func, ast.Attribute)
                and node.func.attr == "register"
                and len(node.args) == 2
                and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)
                and isinstance(node.args[1], ast.Name)
            ):
                calls.append((node.args[0].value, node.args[1].id))
    return {name: classes[cls] for name, cls in calls if cls in classes}


def check_project(checker: Checker, project: dict, cache: Path) -> dict:
    root = cache / project["repo"].replace("/", "__")
    matches: dict[str, Match] = {}
    files = []
    paths = [
        p
        for p in sorted(root.rglob("*.py"))
        if ".git/" not in p.relative_to(root).as_posix() and not skipped(p, p.relative_to(root).as_posix())
    ]
    checker.extended = registered_properties(paths)
    for path in paths:
        rel = path.relative_to(root).as_posix()
        if checker.check_file(path, rel, matches):
            files.append(rel)
    return {
        "repo": project["repo"],
        "files": files,
        "matches": [vars(m) | {"key": m.key} for m in matches.values()],
    }


def apply_review(results: list[dict], review: dict) -> None:
    for result in results:
        verdicts = review.get(result["repo"], {})
        for match in result["matches"]:
            entry = verdicts.get(match["key"]) or review.get("*", {}).get(match["key"])
            match["verdict"], match["why"] = (
                (entry["verdict"], entry["why"]) if entry else ("unreviewed", None)
            )
        blocking = [m for m in result["matches"] if m["verdict"] in ("confirmed", "unreviewed")]
        result["excluded"] = next((m["why"] for m in result["matches"] if m["verdict"] == "excluded"), None)
        result["passes"] = not blocking and bool(result["files"]) and not result["excluded"]
        result["blockers"] = sorted({m["why"] or f"unreviewed {m['key']}" for m in blocking})


def blockers_summary(results: list[dict]) -> list[str]:
    """What stops the failing projects, most common first, and the projects one fix away."""
    failing = [r for r in results if not r["passes"] and not r["excluded"] and r["files"]]
    count: dict[str, list[str]] = defaultdict(list)
    for r in failing:
        for why in r["blockers"]:
            count[why].append(r["repo"])
    lines = ["What stops the others (projects; one project can have several):"]
    for why, repos in sorted(count.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        alone = [r for r in repos if len(next(x for x in failing if x["repo"] == r)["blockers"]) == 1]
        lines.append(f"  {len(repos):>2}  {why}" + (f"  (only this: {', '.join(alone)})" if alone else ""))
    return lines


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--cache", type=Path, default=ROOT / ".corpus")
    parser.add_argument("--json", type=Path, help="write the full results here")
    parser.add_argument("--all", action="store_true", help="also print the matches judged false")
    args = parser.parse_args(argv)
    projects = json.loads((HERE / "projects.json").read_text())["projects"]
    review_path = HERE / "review.json"
    review = json.loads(review_path.read_text()) if review_path.exists() else {}
    checker = Checker()
    results = [check_project(checker, p, args.cache) for p in projects]
    apply_review(results, review)
    for result in results:
        shown = [m for m in result["matches"] if args.all or m["verdict"] not in ("false",)]
        mark = (
            "EXCLUDED"
            if result["excluded"]
            else "PASS"
            if result["passes"]
            else "NO FILES"
            if not result["files"]
            else "FAIL"
        )
        print(f"[{mark}] {result['repo']} ({len(result['files'])} files)")
        for m in shown:
            where = ", ".join(m["where"][:3]) + (" ..." if len(m["where"]) > 3 else "")
            print(f"    {m['verdict']:<11} {m['kind']} {m['name']}: {m['problem']}  [{where}]")
    passed = sum(r["passes"] for r in results)
    counted = [r for r in results if not r["excluded"]]
    print(
        f"\n{passed} of {len(counted)} projects use only what ewsgraph has"
        f" ({len(results) - len(counted)} excluded: they do not run with exchangelib either).\n"
    )
    print("\n".join(blockers_summary(results)))
    if args.json:
        args.json.write_text(json.dumps(results, indent=2) + "\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
