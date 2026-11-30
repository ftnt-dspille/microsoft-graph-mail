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
  live_runs.py branches --env ...                            # every branch, one client, pks recorded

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
VERSION = json.loads((ROOT / "info.json").read_text())["version"]  # the connector's own version, not a copy
ALERT_CONNECTOR = "microsoft-graph-api-security-v2"
ALERT_VERSION = "4.0.1"
CONNECTOR = "microsoft-graph-mail-v2"
PLAYBOOKS = {
    "phish": "Graph Mail - Phishing report triage",
    "notify": "Graph Mail - Notify owner (helper)",
    "forensics": "Graph Mail - Mailbox rule forensics",
    "sweep": "Graph Mail - Suspicious sender sweep",
    "sender-one": "Graph Mail - Sender sweep (one mailbox)",
    "purge": "Purge Reported Phishing Mail",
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
        c.connectors.execute(CONNECTOR, "send_email", version=VERSION, config=CONFIG_NAME, params={
            "from": sender, "body_type": "Rich Text", "subject": subject, "body": bodies[key],
            "to_recipients": mailbox, "cc_recipients": "", "bcc_recipients": "", "iri_list": "",
            "flag": "Not Flagged", "importance": "Normal"})
    found = {}
    for _ in range(48):
        res = c.connectors.execute(CONNECTOR, "get_unread_emails", version=VERSION, config=CONFIG_NAME, params={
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


# -- every branch, one client ---------------------------------------------------------------

BRANCH_STEPS = {  # the step each branch must reach; proves the branch ran, not just the run
    "phish-suspicious": "Quarantine Message", "phish-clean": "Clear Message",
    "notify": "Send Notification", "forensics-present": "Remove Forwarding Rules",
    "forensics-clean": "Log Clean Mailbox", "sweep": "Notify Caller", "sender-one": "Export Count",
    "purge-approve": "Close Out Purged", "purge-partial": "Close Out Partial",
    "purge-reject": "Reject Comment", "purge-no-match": "No Mail Found",
}


def _step_names(result) -> list:
    out = []
    for step in getattr(result, "steps", None) or []:
        name = step.get("name") if isinstance(step, dict) else getattr(step, "name", None)
        if name:
            out.append(str(name))
    return out


def _alert_id(c) -> str:
    """Any existing alert in the tenant (the purge playbook comments on it). Read-only lookup."""
    res = c.connectors.execute(ALERT_CONNECTOR, "get_security_alerts", version=ALERT_VERSION,
                               config=CONFIG_NAME, params={"limit": 5})
    data = res.data or {}
    rows = data if isinstance(data, list) else (data.get("value") or [])
    if not rows:
        sys.exit("no alert in the tenant for the purge comment step")
    return rows[0]["id"]


def _seed_copies(c, sender: str, mailbox: str, subject: str, copies: int) -> None:
    for _ in range(copies):
        c.connectors.execute(CONNECTOR, "send_email", version=VERSION, config=CONFIG_NAME, params={
            "from": sender, "body_type": "Rich Text", "subject": subject, "body": "<p>Purge probe.</p>",
            "to_recipients": mailbox, "cc_recipients": "", "bcc_recipients": "", "iri_list": "",
            "flag": "Not Flagged", "importance": "Normal"})


def _await_copies(c, mailbox: str, subject: str, count: int) -> list:
    """Poll the Inbox search until the purge search sees `count` copies (delivery and index lag)."""
    found: list = []
    for _ in range(60):
        res = c.connectors.execute(CONNECTOR, "search_emails", version=VERSION, config=CONFIG_NAME, params={
            "user_id": mailbox, "source": "Folder Path", "folder_id": "Inbox",
            "odata_query": "$filter=subject eq '{0}'".format(subject.replace("'", "''")),
            "limit": 50, "mark_read": False, "parse_inline": False})
        found = [item["id"] for item in (res.data or []) if item.get("subject") == subject]
        if len(found) >= count:
            return found
        time.sleep(5)
    sys.exit(f"only {len(found)} of {count} probe copies visible to the purge search")


def _purge_inputs(sender: str, mailbox: str, subject: str, alert_id: str, with_bogus: bool) -> dict:
    users = f"{mailbox}, nobody.example.test@example.test" if with_bogus else mailbox
    return {"approver": sender, "phishing_subject": subject, "user_list": users, "alert_id": alert_id}


def _run_and_record(c, label: str, name: str, env_inputs: dict, rows: list, answers=None):
    uuid = resolve_v2(c, name)
    result = c.playbooks.run_and_wait(playbook_uuid=uuid, env=env_inputs, answers=answers, timeout=420)
    steps = _step_names(result)
    reached = BRANCH_STEPS.get(label)
    ok = str(getattr(result, "status", "")).lower() == "finished" and (reached is None or reached in steps)
    rows.append({"branch": label, "playbook": name, "pk": str(getattr(result, "pk", "")),
                 "status": str(getattr(result, "status", "")), "reached": reached,
                 "live": ok, "steps": steps})
    print(f"{label:18s} pk={getattr(result, 'pk', '')} status={getattr(result, 'status', '')} "
          f"reached={reached} {'LIVE' if ok else 'NOT-PROVEN'}")
    return result


def _purge_partial(c, sender: str, mailbox: str, subject: str, alert_id: str, rows: list) -> None:
    """Pause the purge at its approval gate, delete one matched copy (a probe this run made), then
    approve: the bulk delete reports that copy as not found in Error_List and the run takes the
    partial close-out."""
    uuid = resolve_v2(c, PLAYBOOKS["purge"])
    inputs = _purge_inputs(sender, mailbox, subject, alert_id, with_bogus=False)
    trig = c.playbooks.trigger(uuid, env=inputs)
    task_id = trig.task_id if hasattr(trig, "task_id") else trig["task_id"]
    if isinstance(task_id, list):
        task_id = task_id[0]
    run = None
    for _ in range(60):
        run = c.playbooks.last_run(playbook_uuid=uuid)
        if run is not None and str(getattr(run, "task_id", "")) == str(task_id):
            break
        time.sleep(2)
    if run is None:
        sys.exit("purge-partial: the triggered run never appeared")
    run_pk = str(run.pk)
    pending = c.manual_input.pending_for_run(str(task_id), wait=300)
    if not pending:
        sys.exit("purge-partial: no approval gate pending on the run")
    victims = _await_copies(c, mailbox, subject, 2)
    c.connectors.execute(CONNECTOR, "delete_email", version=VERSION, config=CONFIG_NAME, params={
        "user_id": mailbox, "source": "Folder Path", "folder_id": "Inbox", "message_id": victims[0]})
    c.playbooks.approval(run_pk, decision="approve")
    c.playbooks.wait(task_id, timeout=420)
    result = c.playbooks.get_execution(run_pk, step_detail=True)
    steps = _step_names(result)
    rows.append({"branch": "purge-partial", "playbook": PLAYBOOKS["purge"], "pk": run_pk,
                 "status": str(getattr(result, "status", "")), "reached": BRANCH_STEPS["purge-partial"],
                 "live": BRANCH_STEPS["purge-partial"] in steps, "steps": steps})
    print(f"purge-partial      pk={run_pk} approved after one copy was deleted", flush=True)


def run_all_branches(c, env: dict, mailbox: str, sender: str) -> int:
    rows: list = []
    alert_id = _alert_id(c)
    tag = "FS-GM-BR " + time.strftime("%Y%m%d-%H%M%S", time.gmtime())
    print("branch tag:", tag)
    # phish triage: one suspicious (wire transfer keywords) and one clean message
    seeded = seed(c, mailbox, sender, tag)
    _run_and_record(c, "phish-suspicious", PLAYBOOKS["phish"],
                    {"mailbox": mailbox, "message_id": seeded["suspicious"], "reporter": sender}, rows)
    _run_and_record(c, "phish-clean", PLAYBOOKS["phish"],
                    {"mailbox": mailbox, "message_id": seeded["clean"], "reporter": sender}, rows)
    _run_and_record(c, "notify", PLAYBOOKS["notify"],
                    {"from_mailbox": mailbox, "to_address": sender, "subject": tag + " notify",
                     "body": "<p>Notify-owner helper run.</p>"}, rows)
    # forensics: a forwarding rule on the probe mailbox (created here), then the clean re-check
    rule = {"displayName": f"{tag} forward", "sequence": 90, "isEnabled": True,
            "conditions": {"subjectContains": [tag + " forensics"]},
            "actions": {"forwardTo": [{"emailAddress": {"address": sender}}]}}
    c.connectors.execute(CONNECTOR, "execute_api_request", version=VERSION, config=CONFIG_NAME, params={
        "endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules", "method": "POST", "payload": rule})
    _run_and_record(c, "forensics-present", PLAYBOOKS["forensics"], {"mailbox": mailbox, "notify": sender}, rows)
    _run_and_record(c, "forensics-clean", PLAYBOOKS["forensics"], {"mailbox": mailbox, "notify": sender}, rows)
    # sweeps read the probe sender's mail in the probe mailbox
    _run_and_record(c, "sweep", PLAYBOOKS["sweep"], {"sender": sender, "mailboxes": mailbox, "notify": sender}, rows)
    _run_and_record(c, "sender-one", PLAYBOOKS["sender-one"], {"mailbox": mailbox, "sender": sender}, rows)
    # purge: each branch gets its own subject so the searches cannot see each other's copies
    subj = {k: f"{tag} {k}" for k in ("approve", "partial", "reject")}
    _seed_copies(c, sender, mailbox, subj["approve"], 2)
    _await_copies(c, mailbox, subj["approve"], 2)
    # the approve branch also carries a second mailbox that does not exist, so the per-mailbox search
    # error path (ignore_errors) runs in the same purge
    _run_and_record(c, "purge-approve", PLAYBOOKS["purge"],
                    _purge_inputs(sender, mailbox, subj["approve"], alert_id, with_bogus=True), rows,
                    answers={f"Approve purge of '{subj['approve']}' mail?": "approve"})
    _seed_copies(c, sender, mailbox, subj["reject"], 1)
    _await_copies(c, mailbox, subj["reject"], 1)
    _run_and_record(c, "purge-reject", PLAYBOOKS["purge"],
                    _purge_inputs(sender, mailbox, subj["reject"], alert_id, with_bogus=False), rows,
                    answers={f"Approve purge of '{subj['reject']}' mail?": "reject"})
    _run_and_record(c, "purge-no-match", PLAYBOOKS["purge"],
                    _purge_inputs(sender, mailbox, f"{tag} nothing-matches", alert_id, with_bogus=False), rows)
    _seed_copies(c, sender, mailbox, subj["partial"], 2)
    _await_copies(c, mailbox, subj["partial"], 2)
    _purge_partial(c, sender, mailbox, subj["partial"], alert_id, rows)
    write_branch_record(rows)
    print(json.dumps([{k: r[k] for k in ("branch", "pk", "status", "live")} for r in rows], indent=1))
    return 0


def write_branch_record(rows: list) -> None:
    """Branch runs go into the per-op record next to the op rows: op = playbook branch, ref = run pk.
    The tracked file keeps no timestamps; the scratch copy carries the time."""
    tracked = ROOT / "docs" / "live-record.json"
    stamp = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    base = json.loads(tracked.read_text()) if tracked.exists() else []
    base = [r for r in base if not str(r.get("op", "")).startswith("branch:")]
    for r in rows:
        base.append({"op": "branch:" + r["branch"], "version": VERSION,
                     "status": "live" if r["live"] else "not-proven:" + r["status"], "ref": r["pk"]})
    tracked.write_text(json.dumps(base, indent=2) + "\n")
    scratch = ROOT.parent.parent / "Miscellaneous" / "fortisoar" / "scratch" / "live-record-graph-mail.json"
    scratch.parent.mkdir(parents=True, exist_ok=True)
    scratch.write_text(json.dumps([dict(r, captured_at=stamp) for r in base], indent=2) + "\n")


def main(argv: list[str]) -> int:
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("seed")
    s.add_argument("--env", required=True)
    b = sub.add_parser("branches")
    b.add_argument("--env", required=True)
    r = sub.add_parser("run")
    r.add_argument("kind", choices=["phish-suspicious", "phish-clean", "notify", "forensics", "sweep", "sender-one"])
    r.add_argument("--env", required=True)
    r.add_argument("--message-id", default=None)
    args = p.parse_args(argv)
    env = load_env(args.env)
    mailbox = env["M365_TEST_USER_UPN"]
    sender = env["M365_GRAPH_MAIL_SENDER"]
    c = client()
    if args.cmd == "branches":
        return run_all_branches(c, env, mailbox, sender)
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
