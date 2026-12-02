"""``ewsgraph activate``: record a license key, or personal use (see ewsgraph.licensing).

Exit codes: 0 done, 1 refused (Polar said no, or not an ewsgraph key), 2 usage error,
3 Polar could not be reached. The key is never printed in full.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from typing import Any

from . import activate, deactivate, mask, personal, status
from ._api import LicenseAPI, LicenseServiceError

EXIT_OK, EXIT_REFUSED, EXIT_USAGE, EXIT_UNREACHABLE = 0, 1, 2, 3
_TENANT = re.compile(
    r"[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}"
    r"|(?=.{1,253}$)[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9-]{1,63})+"
)


def register(subparsers: Any) -> argparse.ArgumentParser:
    parser = subparsers.add_parser(
        "activate",
        help="record an ewsgraph license key, or personal, noncommercial or open-source-project use",
        description="Activate an ewsgraph license key for the tenant your app works in, or record personal, "
        "noncommercial or open-source-project use (LICENSE.md, LICENSE-EXCEPTION.md). ewsgraph works the "
        "same without either; the record only stops the license warning.",
    )
    parser.add_argument("key", nargs="?", metavar="KEY", help="the license key from your order e-mail")
    parser.add_argument(
        "--tenant", metavar="TENANT", help="Directory (tenant) ID GUID or the tenant's primary domain"
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--personal", action="store_true",
                      help="record personal, noncommercial or open-source-project use (no key)")
    mode.add_argument("--status", action="store_true", help="show what is recorded")
    mode.add_argument("--deactivate", action="store_true", help="free the activation and remove the record")
    parser.set_defaults(func=run)
    return parser


def run(args: argparse.Namespace, *, api: LicenseAPI | None = None, out: Any = None, err: Any = None) -> int:
    out, err = out or sys.stdout, err or sys.stderr
    try:
        if args.status:
            shown = status()
            print(
                json.dumps(shown, indent=2, sort_keys=True) if shown else "No license is recorded.", file=out
            )
            return EXIT_OK
        if args.personal:
            if args.key:
                print("--personal takes no key.", file=err)
                return EXIT_USAGE
            print(personal(), file=out)
            return EXIT_OK
        if args.deactivate:
            done, message = deactivate(api)
        else:
            if not args.key or not args.tenant:
                print(
                    "Give the key and --tenant (the Directory (tenant) ID or primary domain), "
                    "or --personal, --status or --deactivate.",
                    file=err,
                )
                return EXIT_USAGE
            if not _TENANT.fullmatch(args.tenant):
                print(f"--tenant {args.tenant!r} is neither a GUID nor a domain name.", file=err)
                return EXIT_USAGE
            done, message = activate(args.key.strip(), args.tenant.strip(), api)
    except LicenseServiceError as exc:
        print(f"{exc}. Nothing was recorded; ewsgraph works the same. Try again later.", file=err)
        return EXIT_UNREACHABLE
    except ValueError as exc:  # an unreadable license file
        print(str(exc), file=err)
        return EXIT_REFUSED
    text = message if done or not args.key else message.replace(args.key, mask(args.key))
    print(text, file=out if done else err)
    return EXIT_OK if done else EXIT_REFUSED
