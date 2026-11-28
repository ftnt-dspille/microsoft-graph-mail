"""Coverage gate: every operation in info.json needs an output model, a sanitised live success
mock (fixtures/live/<op>.json) that validates against it, a live error mock
(fixtures/live/errors/<op>.json) and at least one offline test that calls it.

A new operation that lacks any of these fails this test, so the bar cannot silently slip.
"""
from __future__ import annotations

import json
import re

from conftest import REPO
from typed import OPERATION_MODELS, validate

FIX = REPO / "fixtures" / "live"
ERRORS = FIX / "errors"
OPS = [o["operation"] for o in json.loads((REPO / "info.json").read_text())["operations"]]


def _test_text() -> str:
    parts = []
    for path in (REPO / "tests").glob("test_*.py"):
        if path.name != "test_operation_coverage.py":
            parts.append(path.read_text())
    return "\n".join(parts)


def test_every_operation_has_an_input_and_output_model():
    missing = [op for op in OPS if op not in OPERATION_MODELS or None in OPERATION_MODELS[op]]
    assert not missing, "no input/output model for: " + ", ".join(missing)


def test_every_operation_has_a_live_success_mock_that_validates():
    problems = []
    for op in OPS:
        path = FIX / (op + ".json")
        if not path.exists():
            problems.append(op + ": no fixtures/live/%s.json" % op)
            continue
        rec = json.loads(path.read_text())
        if rec.get("ok") is not True:
            problems.append(op + ": success mock is not ok=true")
            continue
        try:
            validate(op, rec["data"])
        except Exception as error:  # pydantic ValidationError
            problems.append("%s: mock does not validate (%s)" % (op, str(error).splitlines()[0][:120]))
    assert not problems, "\n".join(problems)


def test_every_operation_has_an_error_mock():
    problems = []
    for op in OPS:
        path = ERRORS / (op + ".json")
        if not path.exists():
            problems.append(op + ": no fixtures/live/errors/%s.json" % op)
            continue
        rec = json.loads(path.read_text())
        if rec.get("ok") is not False:
            problems.append(op + ": error mock must have ok=false")
        if not (rec.get("error") or rec.get("no_graph_error")):
            problems.append(op + ": error mock has neither error text nor a no_graph_error reason")
    assert not problems, "\n".join(problems)


def test_every_operation_is_called_by_an_offline_test():
    text = _test_text()
    untested = [op for op in OPS
                if not re.search(r"ops\.%s\(|operations\[\"%s\"\]|[\"']%s[\"']" % (op, op, op), text)]
    assert not untested, "no offline test calls: " + ", ".join(untested)


def test_every_error_mock_is_for_a_known_operation():
    # A file named <op>--<class> is an extra error class of that operation (e.g. execute_api_request--403).
    stray = sorted(p.stem for p in ERRORS.glob("*.json") if p.stem.split("--")[0] not in OPS)
    assert not stray, "error mocks for unknown operations: " + ", ".join(stray)
