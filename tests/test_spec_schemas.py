"""Validates spec/operations and spec/fields against their schemas. Integrator-owned."""

import json

import jsonschema
import pytest

from ewsgraph.spec_data import spec_root

SPEC = spec_root()


def _cases(sub, schema):
    s = json.loads((SPEC / "schemas" / schema).read_text())
    return [(p, s) for p in sorted((SPEC / sub).glob("*.json"))]


@pytest.mark.parametrize(
    "path,schema",
    _cases("operations", "operation.schema.json") + _cases("fields", "fields.schema.json"),
    ids=lambda v: getattr(v, "name", ""),
)
def test_spec_file_matches_schema(path, schema):
    jsonschema.validate(json.loads(path.read_text()), schema)
