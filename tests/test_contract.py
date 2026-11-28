"""Meta checks: every operation in info.json has an input and an output model, a live
success capture, a live error mock, and an offline test that names it. A new operation
that misses any of these fails the suite."""
import json
import re
from pathlib import Path

import pytest

from conftest import call
from fake_graph import STATE
from typed import OPERATION_MODELS

REPO = Path(__file__).resolve().parent.parent
LIVE = REPO / "fixtures" / "live"
ERRORS = LIVE / "errors"
INFO_OPS = [o["operation"] for o in json.loads((REPO / "info.json").read_text())["operations"]]


def _test_sources():
    return "\n".join(p.read_text() for p in sorted((REPO / "tests").glob("test_*.py"))
                     if p.name != "test_contract.py")


@pytest.mark.parametrize("op", INFO_OPS)
def test_operation_has_input_and_output_models(op):
    assert op in OPERATION_MODELS, op
    model_in, model_out = OPERATION_MODELS[op]
    assert model_in is not None and model_out is not None, op


@pytest.mark.parametrize("op", INFO_OPS)
def test_operation_has_a_live_success_capture(op):
    path = LIVE / (op + ".json")
    assert path.exists(), "no live success capture for " + op
    rec = json.loads(path.read_text())
    assert rec["ok"] is True, op + " capture is an error; keep it under fixtures/live/errors"


@pytest.mark.parametrize("op", INFO_OPS)
def test_operation_has_a_live_error_mock(op):
    path = ERRORS / (op + ".json")
    assert path.exists(), "no live error mock for " + op
    rec = json.loads(path.read_text())
    assert rec["ok"] is False, op
    assert rec.get("error") or rec.get("no_graph_error"), op


@pytest.mark.parametrize("op", INFO_OPS)
def test_operation_is_named_by_an_offline_test(op):
    assert re.search(r"[\"']" + re.escape(op) + r"[\"']", _test_sources()), \
        "no offline test names " + op


def _error_body(text):
    """A live error text is 'Code: message' (Graph's error object) or 'NNN: text' (HTTP status)."""
    text = text.split("  Connector ::")[0].strip()
    code, _, message = text.partition(": ")
    status = {"ErrorItemNotFound": 404, "ResourceNotFound": 404, "Request_ResourceNotFound": 404,
              "ErrorInvalidUser": 404, "ErrorMessageRuleNotFound": 404, "ErrorAccessDenied": 403,
              "InvalidAuthenticationToken": 401, "Unauthorized": 401, "ApplicationThrottled": 429}.get(code, 400)
    return status, {"error": {"code": code, "message": message}}


@pytest.mark.parametrize("op", INFO_OPS)
def test_error_mock_replays_through_the_connector(op, fake, config):
    """The live error (Graph error code and message) comes back as a ConnectorError from the connector."""
    import importlib
    from connectors.core.connector import ConnectorError
    rec = json.loads((ERRORS / (op + ".json")).read_text())
    if rec.get("no_graph_error"):
        pytest.skip(rec["no_graph_error"])
    if rec.get("reported_in") == "Error_List":
        # Per-item Graph errors are data: the call succeeds and the error sits in the result's Error_List.
        STATE.force = _error_body(rec["error"])
        ops = importlib.import_module("graph_mail.operations")
        data = call(ops, config, op, rec["params"])
        code = rec["error"].split(":", 1)[0]
        assert any(code in e["error_msg"] for e in data["Error_List"]), data
        return
    status, body = _error_body(rec["error"])
    STATE.force = (status, body)
    ops = importlib.import_module("graph_mail.operations")
    with pytest.raises(ConnectorError) as exc:
        call(ops, config, op, rec["params"])
    assert body["error"]["code"] in str(exc.value), str(exc.value)


CLASS_MOCKS = sorted(p.name for p in ERRORS.glob("*--*.json"))


@pytest.mark.parametrize("name", CLASS_MOCKS)
def test_error_class_mock_replays_through_the_connector(name, fake, config):
    """Error-class mocks (<op>--401, --403, --429) replay like the per-op error mocks: the Graph
    error comes back as a ConnectorError, or in Error_List for per-item operations. A mock is
    labelled 'synthetic' when the tenant does not produce that class; its replay still proves the
    connector maps the class."""
    import importlib
    from connectors.core.connector import ConnectorError
    rec = json.loads((ERRORS / name).read_text())
    op = rec["operation"]
    assert op in INFO_OPS and rec["ok"] is False, name
    if rec.get("reported_in") == "Error_List":
        STATE.force = _error_body(rec["error"])
        ops = importlib.import_module("graph_mail.operations")
        data = call(ops, config, op, rec["params"])
        code = rec["error"].split(":", 1)[0]
        assert any(code in e["error_msg"] for e in data["Error_List"]), data
        return
    status, body = _error_body(rec["error"])
    STATE.force = (status, body)
    ops = importlib.import_module("graph_mail.operations")
    with pytest.raises(ConnectorError) as exc:
        call(ops, config, op, rec["params"])
    assert body["error"]["code"] in str(exc.value), str(exc.value)
