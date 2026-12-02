"""Runs every spec/fixtures/*.json through the Python package. Integrator-owned."""

import json

import jsonschema
import pytest

from ewsgraph.spec_data import spec_root
from ewsgraph.testing.fixtures import run_fixture

SPEC = spec_root()
SCHEMA = json.loads((SPEC / "schemas/fixture.schema.json").read_text())
FIXTURES = sorted((SPEC / "fixtures").glob("*.json"))


@pytest.mark.parametrize("path", FIXTURES, ids=[p.stem for p in FIXTURES])
def test_fixture(path):
    fixture = json.loads(path.read_text())
    jsonschema.validate(fixture, SCHEMA)
    assert fixture["id"] == path.stem, "file name must equal the fixture id"
    run_fixture(fixture)
