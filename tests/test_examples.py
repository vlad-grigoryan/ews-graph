"""examples/: the ewsgraph script is the exchangelib one with only the import changed. Offline."""

import ast
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def code_lines(path):
    """The lines after the module docstring."""
    source = path.read_text(encoding="utf-8")
    docstring_end = ast.parse(source).body[0].end_lineno
    return source.splitlines()[docstring_end:]


def test_inbox_report_differs_only_in_the_import():
    old = code_lines(EXAMPLES / "inbox_report_exchangelib.py")
    new = code_lines(EXAMPLES / "inbox_report_ewsgraph.py")
    assert len(old) == len(new)
    changed = [(a, b) for a, b in zip(old, new, strict=True) if a != b]
    assert len(changed) == 1
    a, b = changed[0]
    assert a.startswith("from exchangelib import ") and b == a.replace("exchangelib", "ewsgraph", 1)


def test_the_ewsgraph_import_line_works():
    line = next(x for x in code_lines(EXAMPLES / "inbox_report_ewsgraph.py") if x.startswith("from ewsgraph"))
    exec(line, {})
