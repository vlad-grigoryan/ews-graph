"""Review a local Python tree for potential Exchange Online migration issues."""

from __future__ import annotations

import argparse
import ast
import json
import os
import sys
from pathlib import Path

SKIP = {"venv", "env", "node_modules", "build", "dist", "__pycache__", "site-packages"}


def register(subparsers):
    parser = subparsers.add_parser("scan", help=__doc__)
    parser.add_argument("path", type=Path, help="Python file or project directory")
    parser.add_argument("--json", action="store_true", help="print a machine-readable report")
    parser.set_defaults(func=run)


def sources(root: Path):
    if root.is_symlink():
        raise ValueError("Pass a regular file or directory, not a symlink")
    if root.is_file() and root.suffix == ".py":
        yield root
        return
    if not root.is_dir():
        raise ValueError(f"Expected a Python file or directory at {root}")

    def on_error(exc):
        raise exc

    for base, dirs, files in os.walk(root, onerror=on_error):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d not in SKIP)
        for name in sorted(files):
            path = Path(base) / name
            if name.endswith(".py") and not path.is_symlink() and path.is_file():
                yield path


def scan(root: Path):
    from ._compat import ACCOUNT_USE, Checker, Match, add, registered_properties

    paths = list(sources(root))
    base = root if root.is_dir() else root.parent
    checker = Checker()
    checker.extended = registered_properties(paths)
    matches = {}
    imports = []
    for path in paths:
        rel = path.relative_to(base).as_posix()
        try:
            tree = ast.parse(path.read_bytes(), filename=rel)
        except (SyntaxError, ValueError, RecursionError) as exc:
            line = getattr(exc, "lineno", None) or 1
            add(matches, Match("file", rel, "could not parse"), f"{rel}:{line}")
            continue
        direct = checker.check_tree(tree, rel, matches, False)
        if direct:
            imports.append(rel)
        elif ACCOUNT_USE.search(path.read_text(encoding="utf-8", errors="replace")):
            checker.check_tree(tree, rel, matches, True)
    return {
        "files_scanned": len(paths),
        "import_files": imports,
        "findings": [vars(m) for m in matches.values() if imports or m.kind == "file"],
    }


def run(args: argparse.Namespace) -> int:
    try:
        report = scan(args.path)
    except ModuleNotFoundError as exc:
        if exc.name != "exchangelib":
            raise
        print('Install the scanner with pip install "ewsgraph[scan]"', file=sys.stderr)
        return 2
    except (OSError, ValueError, RecursionError) as exc:
        print(f"Scan incomplete: {exc}", file=sys.stderr)
        return 2
    findings = report["findings"]
    imports = report["import_files"]
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        print(f"Scanned {report['files_scanned']} Python files. Files importing exchangelib: {len(imports)}")
        for path in imports:
            print(f"  {path}")
        for m in findings:
            reason = m["detail"] or m["problem"]
            print(f"{', '.join(m['where'])}  {m['kind']} {m['name']}: {reason}")
        if not imports:
            print("No direct exchangelib imports found.")
        else:
            print(f"{len(findings)} potential issues. Verify permissions and behavior on a test mailbox.")
            print("https://sdsoftware.io/guides/exchangelib-to-microsoft-graph/")
    if not imports or any(m["kind"] == "file" for m in findings):
        return 2
    return int(bool(findings))
