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
import json
import re
from collections import defaultdict
from pathlib import Path

from ewsgraph.cli._compat import Checker, Match, registered_properties
from ewsgraph.cli._compat import refused as refused

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]

SKIP_DIR = re.compile(r"(^|/)(tests?|testing|docs?)/")
TEST_NAME = re.compile(r"(^|/)(test_[^/]*|[^/]*_test|conftest)\.py$")
UNIT_TEST = re.compile(r"^\s*(import|from)\s+(pytest|unittest)\b", re.M)


def skipped(path: Path, rel: str) -> bool:
    """Unit tests are not the project's use of exchangelib; a script named *_test.py without a test
    framework is (riscentric's email_microsoft_test.py sends mail)."""
    if SKIP_DIR.search(rel):
        return True
    return bool(TEST_NAME.search(rel)) and bool(UNIT_TEST.search(path.read_text(errors="replace")))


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
