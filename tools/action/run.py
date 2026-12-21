"""Keep checkout modules off the import path and untrusted text out of runner commands."""

import json
import os
import subprocess
import sys
from pathlib import Path


def main():
    workspace = Path(os.environ["GITHUB_WORKSPACE"]).resolve()
    target = workspace / os.environ["SCAN_PATH"]
    strict = os.environ["FAIL_ON_FINDINGS"].lower()
    if strict not in {"true", "false"} or not target.resolve().is_relative_to(workspace):
        sys.exit("Choose a path inside the checkout and a boolean fail-on-findings value.")
    report = Path(sys.argv[1]) / "report.json"
    cli = Path(sys.executable).with_name("ewsgraph")
    with report.open("wb") as output:
        result = subprocess.run(
            [sys.executable, "-I", str(cli), "scan", str(target), "--json"],
            stdout=output,
            stderr=subprocess.PIPE,
            check=False,
        )
    code = result.returncode
    if code not in (0, 1, 2):
        sys.exit("Scanner failed before completing the report.")
    try:
        data = json.loads(report.read_bytes())
    except ValueError:
        if code != 2:
            sys.exit("Invalid scanner report.")
        data = {}
        report.write_text('{"error":"Scan incomplete. Check the input path."}\n')
    with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as out:
        print(f"exit-code={code}\nreport={report}", file=out)
    status = ["No potential issues detected", "Review findings", "Scan incomplete"][code]
    with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as out:
        print(f"### EWS Migration Scanner · {status}\n", file=out)
        print(f"Files with direct imports: {len(data.get('import_files', []))}. "
              f"Finding groups: {len(data.get('findings', []))}.\n", file=out)
        print("Run `ewsgraph scan` locally with the same path for details. "
              "Verify Graph permissions and behavior separately.", file=out)
    print(status)
    return code if code == 2 or strict == "true" else 0


if __name__ == "__main__":
    sys.exit(main())
