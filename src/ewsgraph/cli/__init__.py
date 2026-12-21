"""`ewsgraph` command. Wave 0, integrator-owned.

Subcommands live in their own modules, each exposing `register(subparsers)` which adds a parser
and sets `func=callable(args) -> int`. Streams add a module and a line to SUBCOMMANDS via the
integrator; a missing module is skipped so the CLI works while streams are unfinished.
"""

from __future__ import annotations

import argparse
import importlib
import sys

SUBCOMMANDS = {
    "scan": "ewsgraph.cli.scan",
    "doctor": "ewsgraph.cli.doctor",  # stream DR
    "activate": "ewsgraph.licensing.cli",  # stream C6
}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="ewsgraph")
    subparsers = parser.add_subparsers(dest="command")
    for module_name in SUBCOMMANDS.values():
        try:
            module = importlib.import_module(module_name)
        except ModuleNotFoundError as exc:
            if exc.name and module_name.startswith(exc.name):
                continue
            raise
        module.register(subparsers)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "func", None):
        parser.print_help()
        return 2
    return int(args.func(args) or 0)


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
