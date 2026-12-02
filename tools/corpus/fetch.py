"""Download the corpus: the Python files of each project in projects.json, at its pinned commit.

    python tools/corpus/fetch.py [--cache .corpus]

Each project becomes <cache>/<owner>__<repo>, a shallow blobless git checkout limited to *.py files
under the project's scope (the whole repository when the scope is empty). Nothing downloaded is ever
run: check.py only parses it. The cache stays out of the repository (.gitignore), since the corpus
is other people's code under their own licenses.
"""

from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SKIP = ["!**/site-packages/**", "!**/venv/**", "!**/.venv/**", "!**/node_modules/**"]


def patterns(scope: list[str]) -> list[str]:
    if not scope:
        return ["/*.py", "/**/*.py", *SKIP]
    return [p for d in scope for p in (f"/{d}/*.py", f"/{d}/**/*.py")] + SKIP


def fetch(project: dict, cache: Path) -> Path:
    target = cache / project["repo"].replace("/", "__")
    git = ["git", "-C", str(target)]
    if (target / ".git").exists():
        head = subprocess.run([*git, "rev-parse", "HEAD"], capture_output=True, text=True).stdout.strip()
        if head == project["commit"]:
            return target
    target.mkdir(parents=True, exist_ok=True)
    subprocess.run([*git, "init", "-q"], check=True)
    subprocess.run([*git, "remote", "remove", "origin"], capture_output=True)
    subprocess.run([*git, "remote", "add", "origin", f"https://github.com/{project['repo']}.git"], check=True)
    subprocess.run([*git, "sparse-checkout", "set", "--no-cone", *patterns(project["scope"])], check=True)
    subprocess.run(
        [*git, "fetch", "-q", "--depth", "1", "--filter=blob:none", "origin", project["commit"]], check=True
    )
    subprocess.run([*git, "checkout", "-q", "--detach", "FETCH_HEAD"], check=True)
    return target


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--cache", type=Path, default=ROOT / ".corpus")
    args = parser.parse_args(argv)
    projects = json.loads((HERE / "projects.json").read_text())["projects"]
    for project in projects:
        path = fetch(project, args.cache)
        print(f"{project['repo']}: {sum(1 for _ in path.rglob('*.py'))} files")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
