#!/usr/bin/env python3
"""Capture live responses of the Microsoft Graph Mail connector from a FortiSOAR box.

Every operation runs through the box's installed connector (pyfsr
client.connectors.execute), so the captures are exactly what a playbook gets.
Write operations act on messages this tool seeds itself (send_email from the
sender mailbox to the test mailbox, tagged with a unique subject), so no
existing mail is touched. Output goes to fixtures/live/<operation>.json with
every e-mail address replaced by user@example.test and the tenant domain
replaced by example.test. Never writes secrets anywhere.

Usage:
  capture_graph_mail.py capture --env /path/to/.env.m365   # run the capture matrix
  capture_graph_mail.py sanitize-check                     # fail if real tenant strings are in fixtures

Env keys read from the --env file (never printed): M365_TEST_USER_UPN (the
mailbox the connector reads), M365_GRAPH_MAIL_SENDER (the mailbox that sends the
seeded messages), M365_TEST_USER_UPN_2 (optional second recipient). The box alias
defaults to 159 (PYFSR_INSTANCE overrides). The connector configuration name is
CONFIG_NAME; create it on the box first (pyfsr connectors.upsert_configuration).
"""
from __future__ import annotations

import json
import os
import re
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "fixtures" / "live"
CONNECTOR = "microsoft-graph-mail"
CONFIG_NAME = "M365 Lab"
VERSION = "1.4.0"
TAG_PREFIX = "FS-GM-CAP"
DEFAULT_FOLDER_SOURCE = "Folder Path"
SANITISED_DOMAIN = "example.test"
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
TENANT_RE = re.compile(r"(?i)[a-z0-9-]+\.onmicrosoft\.com")


def load_env(path: str) -> dict:
    env = {}
    for line in Path(path).read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def client():
    from pyfsr.instances import InstanceRegistry
    return InstanceRegistry.load().client(os.environ.get("PYFSR_INSTANCE", "159"))


def sanitize_text(text: str) -> str:
    text = EMAIL_RE.sub("user@" + SANITISED_DOMAIN, text)
    text = TENANT_RE.sub(SANITISED_DOMAIN, text)
    # Threading metadata is opaque base64 and carries no test value; mask it.
    text = re.sub(r'("conversationIndex": ")[^"]*(")', r"\g<1>AQHPLACEHOLDER==\g<2>", text)
    return text


def sanitize(obj):
    return json.loads(sanitize_text(json.dumps(obj, indent=2, default=str)))


def _execute(c, op: str, params: dict):
    """Run one operation; return (ok, data_or_error). Data is the ExecuteResult.data."""
    try:
        res = c.connectors.execute(CONNECTOR, op, config=CONFIG_NAME, params=params)
        data = getattr(res, "data", res)
        return True, data
    except Exception as exc:  # the captured error is the evidence
        return False, str(exc)[:1000]


def _save(op: str, params: dict, ok: bool, payload, sender_for_sanitise: str = "") -> None:
    FIXTURES.mkdir(parents=True, exist_ok=True)
    record = {"operation": op, "connector": CONNECTOR, "version": VERSION,
              "params": params, "ok": ok}
    if ok:
        record["data"] = payload
    else:
        record["error"] = payload
    (FIXTURES / f"{op}.json").write_text(json.dumps(sanitize(record), indent=2, default=str) + "\n")
    print(f"  {op:28s} {'OK' if ok else 'ERR'}  {str(payload)[:140]}")


def _wait_delivered(c, upn: str, subjects: list, folder: str, tries: int = 48) -> dict:
    """Poll the unread list until every seeded subject is visible (mail delivery and
    the search index both lag; the unread list is the faster of the two)."""
    found: dict = {}
    for _ in range(tries):
        ok, data = _execute(c, "get_unread_emails", {
            "user_id": upn, "source": DEFAULT_FOLDER_SOURCE, "folder_id": folder, "limit": 50,
            "mark_as_read": False, "parse_inline": False, "save_email": False})
        if ok and data:
            for item in data:
                if item.get("subject") in subjects:
                    found[item["subject"]] = item["id"]
        if len(found) == len(subjects):
            break
        time.sleep(5)
    return found


def capture(env_path: str) -> None:
    env = load_env(env_path)
    mailbox = env["M365_TEST_USER_UPN"]
    sender = env["M365_GRAPH_MAIL_SENDER"]
    c = client()
    tag = f"{TAG_PREFIX} {time.strftime('%Y%m%d-%H%M%S', time.gmtime())}"
    print(f"capture tag: {tag}")

    # Seed three messages from the sender to the mailbox with the connector's own send_email.
    seeded = {}
    for key, body in (("A", "Capture message A (categories, copy)."),
                      ("B", "Capture message B (forward, reply)."),
                      ("C", "Capture message C (move, delete).")):
        subject = f"{tag} {key}"
        params = {"from": sender, "body_type": "Rich Text", "subject": subject, "body": f"<p>{body}</p>",
                  "to_recipients": mailbox, "cc_recipients": "", "bcc_recipients": "", "iri_list": "",
                  "flag": "Not Flagged", "importance": "Normal"}
        ok, data = _execute(c, "send_email", params)
        if key == "A":
            _save("send_email", params, ok, data)
        seeded[key] = subject
        if not ok:
            sys.exit(f"seed send failed: {data}")

    found = _wait_delivered(c, mailbox, list(seeded.values()), "Inbox")
    ids = {key: found[subject] for key, subject in seeded.items() if subject in found}
    if len(ids) != 3:
        sys.exit(f"seeded messages not delivered after wait: found {len(ids)} of 3")

    # Graph needs the network message id of a message the tenant delivered. Read it from
    # seeded message A's headers and submit that delivered message (category Not Junk).
    ok, hdr = _execute(c, "execute_api_request", {
        "endpoint": f"/v1.0/users/{mailbox}/messages/{ids['A']}", "method": "GET",
        "query_params": {"$select": "internetMessageHeaders,subject"}})
    network_id = next((h["value"] for h in (hdr.get("internetMessageHeaders", []) if ok else [])
                       if h.get("name") == "X-MS-Exchange-Organization-Network-Message-Id"), "")
    eml = (f"X-MS-Exchange-Organization-Network-Message-Id: {network_id}\n"
           f"From: {sender}\nTo: {mailbox}\nSubject: {seeded['A']}\n\nBenign capture message.\n")
    ok, data = _execute(c, "get_folders", {"user_id": mailbox, "limit": 20})
    _save("get_folders", {"user_id": mailbox, "limit": 20}, ok, data)

    p = {"user_id": mailbox, "source_folder": DEFAULT_FOLDER_SOURCE, "folder_id": "Inbox", "limit": 10}
    ok, data = _execute(c, "get_child_folders", p)
    _save("get_child_folders", p, ok, data)

    p = {"user_id": mailbox, "source": DEFAULT_FOLDER_SOURCE, "folder_id": "Inbox", "limit": 10,
         "mark_as_read": False, "parse_inline": False, "save_email": False}
    ok, data = _execute(c, "get_unread_emails", p)
    _save("get_unread_emails", p, ok, data)

    p = {"user_id": mailbox, "source": DEFAULT_FOLDER_SOURCE, "folder_id": "Inbox", "search": tag,
         "limit": 10, "mark_read": False, "parse_inline": False}
    ok, data = _execute(c, "search_emails", p)
    _save("search_emails", p, ok, data)

    p = {"user_id": mailbox, "message_id": ids["A"]}
    ok, data = _execute(c, "get_email_categories", p)
    _save("get_email_categories", p, ok, data)

    p = {"user_id": mailbox, "message_id": ids["A"], "category": "FS-GM-Capture"}
    ok, data = _execute(c, "add_email_category", p)
    _save("add_email_category", p, ok, data)
    ok, data = _execute(c, "remove_email_category", p)
    _save("remove_email_category", p, ok, data)

    p = {"user_id": mailbox, "destination_folder": DEFAULT_FOLDER_SOURCE, "folder_id": "Archive",
         "message_id": ids["A"]}
    ok, data = _execute(c, "copy_email", p)
    _save("copy_email", p, ok, data)

    p = {"user_id": mailbox, "destination_folder": DEFAULT_FOLDER_SOURCE, "folder_id": "Archive",
         "message_id": ids["C"]}
    ok, data = _execute(c, "move_email", p)
    _save("move_email", p, ok, data)

    p = {"user_id": mailbox, "source": DEFAULT_FOLDER_SOURCE, "folder_id": "Inbox", "message_id": ids["A"]}
    ok, data = _execute(c, "delete_email", p)
    _save("delete_email", p, ok, data)

    p = {"from_recipients": mailbox, "to_recipients": sender, "message_id": ids["B"],
         "body": "Forwarded for review (capture)."}
    ok, data = _execute(c, "forward_email", p)
    _save("forward_email", p, ok, data)

    p = {"from_recipients": mailbox, "message_id": ids["B"], "to": sender,
         "body": "Reply from the connector capture."}
    ok, data = _execute(c, "send_email_as_reply", p)
    _save("send_email_as_reply", p, ok, data)

    p = {"input": "Email Content Threat Submission",
         "@odata.type": "#microsoft.graph.security.emailContentThreatSubmission",
         "category": "Not Junk", "recipientEmailAddress": mailbox,
         "fileContent": eml}
    ok, data = _execute(c, "create_email_threat_submission", p)
    _save("create_email_threat_submission", p, ok, data)

    p = {"endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules", "method": "GET"}
    ok, data = _execute(c, "execute_api_request", p)
    _save("execute_api_request", p, ok, data)

    ok, data = _execute(c, "get_email_templates", {})
    _save("get_email_templates", {}, ok, data)


def sanitize_check() -> int:
    bad = []
    for path in sorted(FIXTURES.glob("*.json")):
        text = path.read_text()
        if EMAIL_RE.search(text.replace("user@" + SANITISED_DOMAIN, "")) or TENANT_RE.search(text):
            bad.append(path.name)
    if bad:
        print("sanitize-check FAILED:", ", ".join(bad))
        return 1
    print("sanitize-check ok:", len(list(FIXTURES.glob("*.json"))), "fixtures")
    return 0


def main(argv: list[str]) -> int:
    if not argv:
        print(__doc__)
        return 2
    cmd = argv[0]
    if cmd == "capture":
        env_path = argv[argv.index("--env") + 1]
        capture(env_path)
        return sanitize_check()
    if cmd == "sanitize-check":
        return sanitize_check()
    print(__doc__)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
