"""The tracked live record pin: coherent, current, and clean (the fleet-wide gate).

Ported from microsoft-graph-api-security's tests/test_live_record.py. Before this
gate, a connector's whole offline suite could pass against a stale tracked record:
the record is re-captured at every version bump, and nothing asserted it actually
was at the current version. These tests fail CI the moment docs/live-record.json
and info.json disagree.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
RECORD = REPO / "docs" / "live-record.json"
PASSING_STATUS = {"ok", "expected-error"}


def _info():
    return json.loads((REPO / "info.json").read_text())


def _record():
    return json.loads(RECORD.read_text())


def test_the_tracked_record_is_at_the_current_version():
    """The pin: the connector's own version must match the record it ships.

    The live harness re-captures docs/live-record.json at every version bump; a
    mismatch here means a release went out carrying the previous version's proof.
    """
    record = _record()
    assert record["version"] == _info()["version"], (
        "docs/live-record.json tracks version %s but info.json is at %s: re-capture "
        "the record before shipping" % (record["version"], _info()["version"])
    )


def test_the_record_counts_its_op_rows():
    record = _record()
    assert record["ops_total"] == len(record["ops"])


def test_every_row_is_at_the_record_version():
    """A merged-in partial re-run must not leave rows from an older capture."""
    record = _record()
    for row in record["ops"] + record["branches"]:
        assert row["version"] == record["version"], "%s is from version %s" % (
            row.get("op") or row.get("branch"), row["version"]
        )


def test_rows_carry_live_results():
    """Op rows pass (ok or an expected, captured error); branch rows ran live."""
    record = _record()
    for row in record["ops"]:
        assert row["status"] in PASSING_STATUS, (row["op"], row["status"])
    for row in record["branches"]:
        assert row["result"] == "live", (row["branch"], row["result"])


def test_the_record_holds_no_addresses_identifiers_or_timestamps():
    """The record is published; nothing tying it to a box or a capture date."""
    text = RECORD.read_text()
    assert not re.search(r"\b\d{1,3}(\.\d{1,3}){3}\b", text), "an IPv4 address"
    assert not re.search(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}", text, re.I), "a GUID"
    assert not re.search(r"\d{4}-\d{2}-\d{2}", text), "a date"
