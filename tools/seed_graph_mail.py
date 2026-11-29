#!/usr/bin/env python3
"""Seed the probe mail for the live harness: writes scratch/seed.json (gitignored).

Sends each probe through the box's installed connector (send_email, and a draft sent through
execute_api_request for the attachment probes), waits until the mailbox shows them, and records
their message and attachment ids plus a mailbox rule and the alert the purge branches comment on.
live.yaml reads these values as ${seed:...} placeholders. Ops that consume a probe (move, delete,
bulk delete, the phishing triage that quarantines a message) need a fresh seed, so run
`make seed` before every `make live`.

Usage (through make, which loads the credentials with envrun):
    make seed INSTANCE=<pyfsr-alias> LIVE_ENV=<envrun file>

Environment (names only; the values come from the envrun file and are never printed):
    M365_TEST_USER_UPN         the test mailbox the connector reads and the purge searches
    M365_GRAPH_MAIL_SENDER     the sender mailbox that seeds the probes
    GRAPH_MAIL_PROTECTED_PREFIXES  comma-separated UPN prefixes that must never be written to (default: bob)

The seed refuses a protected prefix outright. It writes to the two mailboxes above and nothing else.
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SEED = ROOT / "scratch" / "seed.json"
CONNECTOR = "microsoft-graph-mail-v2"
CONFIG_NAME = "M365 Lab"
ALERT_CONNECTOR = "microsoft-graph-api-security-v2"
PROBES = ("a", "b", "c", "d", "g")  # a: categories and copy, b: forward and reply, c: move, d: delete, g: bulk delete


def _data(res):
    if str(getattr(res, "status", "Success") or "Success").lower() not in ("success", "none"):
        raise SystemExit("seed refused: %s" % (getattr(res, "message", None) or res.status))
    return getattr(res, "data", res)


def _send(c, sender: str, mailbox: str, subject: str, body: str, version: str) -> None:
    c.connectors.execute(CONNECTOR, "send_email", version=version, config=CONFIG_NAME, params={
        "from": sender, "body_type": "Rich Text", "subject": subject, "body": "<p>%s</p>" % body,
        "to_recipients": mailbox, "cc_recipients": "", "bcc_recipients": "", "iri_list": "",
        "flag": "Not Flagged", "importance": "Normal"})


def _await_subjects(c, mailbox: str, subjects: list, version: str, tries: int = 60) -> dict:
    """Poll the unread list until every subject shows (delivery lags the send)."""
    found: dict = {}
    for _ in range(tries):
        res = c.connectors.execute(CONNECTOR, "get_unread_emails", version=version, config=CONFIG_NAME, params={
            "user_id": mailbox, "source": "Folder Path", "folder_id": "Inbox", "limit": 50,
            "mark_as_read": False, "parse_inline": False, "save_email": False})
        for item in _data(res) or []:
            if item.get("subject") in subjects:
                found[item["subject"]] = item["id"]
        if len(found) == len(subjects):
            return found
        time.sleep(5)
    raise SystemExit("seed: probes not delivered (%d of %d)" % (len(found), len(subjects)))


def _attachment_probe(c, sender: str, mailbox: str, subject: str, attachments: list, version: str) -> str:
    """Create a draft with attachments, send it, and return its id in the test Inbox."""
    draft = {"subject": subject, "body": {"contentType": "Text", "content": "Attachment probe."},
             "toRecipients": [{"emailAddress": {"address": mailbox}}], "attachments": attachments}
    created = _data(c.connectors.execute(CONNECTOR, "execute_api_request", version=version, config=CONFIG_NAME,
                                         params={"endpoint": "/v1.0/users/%s/messages" % sender,
                                                 "method": "POST", "payload": draft}))
    _data(c.connectors.execute(CONNECTOR, "execute_api_request", version=version, config=CONFIG_NAME,
                               params={"endpoint": "/v1.0/users/%s/messages/%s/send" % (sender, created["id"]),
                                       "method": "POST"}))
    return _await_subjects(c, mailbox, [subject], version)[subject]


def _first_attachment(c, mailbox: str, message_id: str, version: str) -> str:
    rows = _data(c.connectors.execute(CONNECTOR, "list_attachments", version=version, config=CONFIG_NAME,
                                      params={"user_id": mailbox, "message_id": message_id}))
    if not rows:
        raise SystemExit("seed: attachment probe has no attachment")
    return rows[0]["id"]


def _protected(address: str, prefixes: list) -> bool:
    local = address.split("@", 1)[0].lower()
    return any(local.startswith(p) for p in prefixes)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--instance", default=os.environ.get("PYFSR_INSTANCE", ""))
    args = ap.parse_args(argv)
    if not args.instance:
        ap.error("needs --instance or PYFSR_INSTANCE (no default box)")
    mailbox = os.environ.get("M365_TEST_USER_UPN", "")
    sender = os.environ.get("M365_GRAPH_MAIL_SENDER", "")
    if not mailbox or not sender:
        print("seed: set M365_TEST_USER_UPN and M365_GRAPH_MAIL_SENDER in the envrun file", file=sys.stderr)
        return 2
    prefixes = [p.strip().lower() for p in os.environ.get("GRAPH_MAIL_PROTECTED_PREFIXES", "bob").split(",") if p.strip()]
    if _protected(mailbox, prefixes) or _protected(sender, prefixes):
        print("seed refused: a mailbox is on the protected list", file=sys.stderr)
        return 2

    from pyfsr.instances import InstanceRegistry
    c = InstanceRegistry.load().client(args.instance)
    version = c.connectors.resolve_version(CONNECTOR)
    tag = "FS-GM-LIVE " + time.strftime("%Y%m%d-%H%M%S", time.gmtime())
    subj = {k: "%s %s" % (tag, k) for k in PROBES}
    bodies = {"a": "Probe A (categories, copy, read).", "b": "Probe B (forward, reply).",
              "c": "Probe C (move).", "d": "Probe D (delete).", "g": "Probe G (bulk delete)."}
    for key in PROBES:
        _send(c, sender, mailbox, subj[key], bodies[key], version)
    sus, clean = tag + " wire transfer urgent", tag + " lunch on friday"
    _send(c, sender, mailbox, sus, "Wire transfer needed today, reply with the account details.", version)
    _send(c, sender, mailbox, clean, "Lunch on Friday?", version)
    found = _await_subjects(c, mailbox, list(subj.values()) + [sus, clean], version)

    file_id = _attachment_probe(c, sender, mailbox, tag + " file attachment", [{
        "@odata.type": "#microsoft.graph.fileAttachment", "name": "probe-invoice.txt",
        "contentType": "text/plain", "contentBytes": base64.b64encode(b"Probe invoice").decode()}], version)
    item_id = _attachment_probe(c, sender, mailbox, tag + " item attachment", [{
        "@odata.type": "#microsoft.graph.itemAttachment", "name": "Probe note",
        "item": {"@odata.type": "#microsoft.graph.message", "subject": "Probe note",
                 "body": {"contentType": "Text", "content": "Note body."}}}], version)

    rule = _data(c.connectors.execute(CONNECTOR, "execute_api_request", version=version, config=CONFIG_NAME,
                                      params={"endpoint": "/v1.0/users/%s/mailFolders/inbox/messageRules" % mailbox,
                                              "method": "POST", "payload": {
                                                  "displayName": tag + " rule", "sequence": 90, "isEnabled": True,
                                                  "conditions": {"subjectContains": [tag]},
                                                  "actions": {"forwardTo": [{"emailAddress": {"address": sender}}]}}}))

    alerts = _data(c.connectors.execute(ALERT_CONNECTOR, "get_security_alerts", version="4.0.1",
                                        config=CONFIG_NAME, params={"limit": 5}))
    rows = alerts.get("value", []) if isinstance(alerts, dict) else alerts
    if not rows:
        raise SystemExit("seed: no alert in the tenant for the purge comment step")

    seed = {
        "tag": tag,
        "probe_a_id": found[subj["a"]], "probe_b_id": found[subj["b"]], "probe_c_id": found[subj["c"]],
        "probe_d_id": found[subj["d"]], "probe_g_id": found[subj["g"]],
        "suspicious_id": found[sus], "clean_id": found[clean],
        "file_message_id": file_id, "file_attachment_id": _first_attachment(c, mailbox, file_id, version),
        "item_message_id": item_id, "item_attachment_id": _first_attachment(c, mailbox, item_id, version),
        "rule_id": rule["id"], "alert_id": rows[0]["id"],
    }
    SEED.parent.mkdir(parents=True, exist_ok=True)
    SEED.write_text(json.dumps(seed, indent=2) + "\n", encoding="utf-8")
    print("seed: wrote %s (%d values, tag refreshed)" % (SEED, len(seed)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
