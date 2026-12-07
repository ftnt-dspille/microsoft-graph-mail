"""Playbook checks: every connector step's mock_result validates against the
operation's typed output model, the start steps deliver their inputs (module +
inputVariables), and the compiled JSON matches the YAML."""
import json
from pathlib import Path

import pytest
import yaml
from pydantic import ValidationError

from typed import OPERATION_MODELS, validate

REPO = Path(__file__).resolve().parent.parent
YAML_PATH = REPO / "playbooks" / "playbooks.yaml"
JSON_PATH = REPO / "playbooks" / "playbooks.json"


def _playbooks():
    """Hand-written playbooks. The generated per-operation samples ("<Label>: <Operation>") carry no
    mock_result and are not part of these checks."""
    label = json.loads((REPO / "info.json").read_text())["label"]
    return [pb for pb in yaml.safe_load(YAML_PATH.read_text())["playbooks"]
            if not pb["name"].startswith(label + ": ")]


def _connector_steps():
    for pb in _playbooks():
        for step in pb["steps"]:
            if step.get("type") == "connector":
                yield pb["name"], step


def test_two_use_case_playbooks_with_inputs():
    pbs = _playbooks()
    assert [p["name"] for p in pbs] == [
        "Graph Mail - Phishing report triage",
        "Graph Mail - Notify owner (helper)",
        "Graph Mail - Mailbox rule forensics",
        "Graph Mail - Suspicious sender sweep",
        "Graph Mail - Sender sweep (one mailbox)",
        "Purge Reported Phishing Mail",
        "Purge Reported Phishing Mail - Search (one mailbox)",
    ]
    for pb in pbs:
        start = pb["steps"][0]
        assert start["type"] == "start" and start["module"] and start["inputVariables"]


SECURITY_CONNECTOR = "microsoft-graph-api-security-v2"


def test_every_connector_step_has_a_known_operation_and_a_mock():
    seen = 0
    for name, step in _connector_steps():
        seen += 1
        if step["connector"] == SECURITY_CONNECTOR:
            # The alert comment lives on the security connector; its own tests validate the model.
            assert step["operation"] == "add_alert_comment", name
            assert "mock_result" in step and step["config"] == "M365 Lab", name
            continue
        assert step["connector"] == "microsoft-graph-mail-v2", name
        assert step["operation"] in OPERATION_MODELS, step["operation"]
        assert step["config"] == "M365 Lab", "{0} / {1}".format(name, step["name"])
        assert "mock_result" in step, "{0} / {1} has no mock_result".format(name, step["name"])
    assert seen >= 12


def test_mock_results_validate_against_the_typed_models():
    for name, step in _connector_steps():
        if step["connector"] == SECURITY_CONNECTOR:
            continue
        try:
            validate(step["operation"], step["mock_result"]["data"])
        except ValidationError as error:
            pytest.fail("{0} / {1} ({2}) mock does not match its model: {3}".format(
                name, step["name"], step["operation"], str(error)[:600]))


def test_phishing_branch_quarantines_and_clean_branch_only_tags():
    pb = _playbooks()[0]
    steps = {s["name"]: s for s in pb["steps"]}
    assert steps["Quarantine Message"]["operation"] == "move_email"
    assert steps["Quarantine Message"]["params"]["folder_id"] == "Junk Email"
    assert steps["Clear Message"]["operation"] == "add_email_category"
    assert "move_email" not in {s["operation"] for s in steps.values() if s["name"].startswith("Clear")}


def test_compiled_json_matches_the_yaml_names():
    assert JSON_PATH.exists(), "run python3 playbooks/build.py"
    data = json.loads(JSON_PATH.read_text())
    names = {w["name"] for w in data["data"][0]["workflows"]}
    assert names == {p["name"] for p in yaml.safe_load(YAML_PATH.read_text())["playbooks"]}
