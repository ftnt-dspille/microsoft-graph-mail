"""The tracked live record is coherent and clean, and says so when it is older than the connector."""
from __future__ import annotations

import json
import re
import warnings
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
RECORD = REPO / "docs" / "live-record.json"
PASSING_STATUS = {"ok", "expected-error"}


def _info():
    return json.loads((REPO / "info.json").read_text())


def _record():
    return json.loads(RECORD.read_text())


def test_an_older_live_record_is_only_a_warning():
    """A live run cannot always be repeated. The offline tests cover what changed since."""
    ran, now = _record()["version"], _info()["version"]
    if ran != now:
        warnings.warn("The last live run was on %s, this is %s: call only %s live-tested" % (ran, now, ran), stacklevel=1)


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
