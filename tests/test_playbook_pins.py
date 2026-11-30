"""Shipped playbooks carry no box config IDs and pin this connector to info.json's version."""
import json
import re
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
UUID = re.compile(r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")


def _steps():
    doc = json.loads((REPO / "playbooks/playbooks.json").read_text())
    for coll in doc.get("data", []):
        for wf in coll.get("workflows", []):
            for st in wf.get("steps", []):
                yield wf["name"], st["name"], st.get("arguments") or {}


def test_no_box_config_ids():
    bad = [(w, s) for w, s, a in _steps() if isinstance(a.get("config"), str) and UUID.match(a["config"])]
    assert not bad, f"box config UUIDs in playbooks.json (use config ''): {bad}"


def test_own_connector_pinned_to_info_version():
    info = json.loads((REPO / "info.json").read_text())
    bad = [(w, s, a.get("version")) for w, s, a in _steps()
           if a.get("connector") == info["name"] and a.get("version") != info["version"]]
    assert not bad, f"steps not pinned to {info['version']}: {bad}"
