#!/usr/bin/env python3
"""Seed test mail and run each playbook branch live on a FortiSOAR box.

Seeding uses the connector's own send_email (sender mailbox to the test mailbox),
tagged with a unique subject, so no existing mail is touched. Runs go through
pyfsr playbooks.run_and_wait with the inputs as top-level trigger keys (env=),
which is the delivery shape the start steps declare.

Usage:
  live_runs.py seed --env /path/to/.env.m365                 # print the seeded message ids
  live_runs.py run phish-suspicious --env ... --message-id ID
  live_runs.py run phish-clean --env ... --message-id ID
  live_runs.py run notify --env ...
  live_runs.py run forensics --env ...
  live_runs.py run sweep --env ...
  live_runs.py run sender-one --env ...

Env keys read (never printed): M365_TEST_USER_UPN, M365_GRAPH_MAIL_SENDER.
PYFSR_INSTANCE selects the box (required). The connector configuration is
"M365 Lab".
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CONFIG_NAME = "M365 Lab"
CONNECTOR = "microsoft-graph-mail-v2"
PLAYBOOKS = {
    "phish": "Graph Mail - Phishing report triage",
    "notify": "Graph Mail - Notify owner (helper)",
    "forensics": "Graph Mail - Mailbox rule forensics",
    "sweep": "Graph Mail - Suspicious sender sweep",
    "sender-one": "Graph Mail - Sender sweep (one mailbox)",
}


def load_env(path: str) -> dict:
    env = {}
    for line in Path(path).read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def instance_alias() -> str:
    """The pyfsr registry alias of the box to run against (set PYFSR_INSTANCE; no default)."""
    alias = os.environ.get("PYFSR_INSTANCE", "").strip()
    if not alias:
        sys.exit("set PYFSR_INSTANCE to the pyfsr alias of the FortiSOAR box")
    return alias


def client():
    from pyfsr.instances import InstanceRegistry
    return InstanceRegistry.load().client(instance_alias())


def seed(c, mailbox: str, sender: str, tag: str) -> dict:
    """Send the two seeded messages (phishing-like and benign) and return their ids."""
    subjects = {"suspicious": f"{tag} wire transfer urgent", "clean": f"{tag} lunch on friday"}
    bodies = {"suspicious": "<p>Wire transfer needed today, reply with the account details.</p>",
              "clean": "<p>Lunch on Friday?</p>"}
    for key, subject in subjects.items():
        c.connectors.execute(CONNECTOR, "send_email", config=CONFIG_NAME, params={
            "from": sender, "body_type": "Rich Text", "subject": subject, "body": bodies[key],
            "to_recipients": mailbox, "cc_recipients": "", "bcc_recipients": "", "iri_list": "",
            "flag": "Not Flagged", "importance": "Normal"})
    found = {}
    for _ in range(48):
        res = c.connectors.execute(CONNECTOR, "get_unread_emails", config=CONFIG_NAME, params={
            "user_id": mailbox, "source": "Folder Path", "folder_id": "Inbox", "limit": 50,
            "mark_as_read": False, "parse_inline": False, "save_email": False})
        for item in res.data or []:
            for key, subject in subjects.items():
                if item.get("subject") == subject:
                    found[key] = item["id"]
        if len(found) == 2:
            break
        time.sleep(5)
    if len(found) != 2:
        sys.exit(f"seeded messages not delivered: {sorted(found)}")
    return found


def describe(run) -> str:
    status = getattr(run, "status", None) or (run.get("status") if isinstance(run, dict) else None)
    return str(status)


def v2_collection_uuid() -> str:
    """uuid of the v2 sample collection, read from the build output."""
    doc = json.loads((ROOT / "playbooks" / "playbooks.json").read_text())
    return doc["data"][0]["uuid"]


def resolve_v2(c, name: str) -> str:
    """uuid of the v2 workflow. Name lookup alone is ambiguous: the box also holds the
    same-named workflows of the older graph-mail collection, so match the collection too."""
    coll = v2_collection_uuid()
    rows = [r for r in c.playbooks.find(name=name) if r["collection"].rsplit("/", 1)[-1] == coll]
    if len(rows) != 1:
        sys.exit(f"expected one {name!r} in the v2 collection, found {len(rows)}")
    return rows[0]["uuid"]


def run_branch(c, kind: str, env: dict, message_id: str | None, mailbox: str, sender: str) -> None:
    name = PLAYBOOKS[kind]
    uuid = resolve_v2(c, name)
    if kind == "notify":
        inputs = {"from_mailbox": mailbox, "to_address": sender,
                  "subject": "Graph Mail helper check", "body": "<p>Notify-owner helper run.</p>"}
    elif kind == "forensics":
        inputs = {"mailbox": mailbox, "notify": sender}
    elif kind == "sweep":
        inputs = {"sender": sender, "mailboxes": mailbox, "notify": sender}
    elif kind == "sender-one":
        inputs = {"mailbox": mailbox, "sender": sender}
    else:
        inputs = {"mailbox": mailbox, "message_id": message_id, "reporter": sender}
    result = c.playbooks.run_and_wait(playbook_uuid=uuid, env=inputs, timeout=300)
    print(f"{name}")
    print(f"  run status: {describe(result)}")
    run_id = getattr(result, "id", None) or getattr(result, "pk", None) or getattr(result, "task_id", None)
    print(f"  run id: {run_id}")
    steps = getattr(result, "steps", None) or []
    for step in steps:
        label = step.get("name") if isinstance(step, dict) else getattr(step, "name", "")
        st = step.get("status") if isinstance(step, dict) else getattr(step, "status", "")
        print(f"    {str(label):40s} {st}")


def main(argv: list[str]) -> int:
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("seed")
    s.add_argument("--env", required=True)
    r = sub.add_parser("run")
    r.add_argument("kind", choices=["phish-suspicious", "phish-clean", "notify", "forensics", "sweep", "sender-one"])
    r.add_argument("--env", required=True)
    r.add_argument("--message-id", default=None)
    args = p.parse_args(argv)
    env = load_env(args.env)
    mailbox = env["M365_TEST_USER_UPN"]
    sender = env["M365_GRAPH_MAIL_SENDER"]
    c = client()
    if args.cmd == "seed":
        tag = f"FS-GM-LIVE {time.strftime('%Y%m%d-%H%M%S', time.gmtime())}"
        ids = seed(c, mailbox, sender, tag)
        print(json.dumps({"tag": tag, "suspicious_id": ids["suspicious"], "clean_id": ids["clean"]}, indent=2))
        return 0
    if args.kind in ("notify", "forensics", "sweep", "sender-one"):
        run_branch(c, args.kind, env, None, mailbox, sender)
    else:
        if not args.message_id:
            sys.exit("--message-id required for phish branches (use the seed command)")
        run_branch(c, "phish", env, args.message_id, mailbox, sender)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
