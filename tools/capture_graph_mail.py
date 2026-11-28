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
needs PYFSR_INSTANCE set to the box alias. The connector configuration name is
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
CONNECTOR = "microsoft-graph-mail-v2"
CONFIG_NAME = "M365 Lab"
VERSION = "3.0.1"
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


def instance_alias() -> str:
    """The pyfsr registry alias of the box to run against (set PYFSR_INSTANCE; no default)."""
    alias = os.environ.get("PYFSR_INSTANCE", "").strip()
    if not alias:
        sys.exit("set PYFSR_INSTANCE to the pyfsr alias of the FortiSOAR box")
    return alias


def client():
    from pyfsr.instances import InstanceRegistry
    return InstanceRegistry.load().client(instance_alias())


GUID_RE = re.compile(r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b")
ISO_DATE_RE = re.compile(r"(?<!\d)202[5-7]-\d{2}-\d{2}(?!\d)")
COMPACT_DATE_RE = re.compile(r"(?<!\d)202[5-7](?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?!\d)")
IPV4_RE = re.compile(r"(?<![\w.])\d{1,3}(?:\.\d{1,3}){3}(?![\w.])")
B64_RE = re.compile(r"[A-Za-z0-9+/]{60,}={0,2}")
SAMPLE_DAY = "2024-01-15"
_GUIDS: dict = {}


def _placeholder_guid(match) -> str:
    """One placeholder per distinct GUID, all in the documentation range of all-zero GUIDs."""
    raw = match.group(0)
    if raw.startswith("00000000-0000-0000-0000-0000000000"):
        return raw
    if raw not in _GUIDS:
        _GUIDS[raw] = "00000000-0000-0000-0000-0000000000%02x" % (len(_GUIDS) + 1)
    return _GUIDS[raw]


def _doc_ip(raw: str) -> bool:
    import ipaddress
    try:
        ip = ipaddress.ip_address(raw)
    except ValueError:
        return True  # not an address: leave it alone
    return any(ip in ipaddress.ip_network(n) for n in ("192.0.2.0/24", "198.51.100.0/24", "203.0.113.0/24"))


def _sanitize_b64_mail(match) -> str:
    """Base64 blobs that hold a message (fileContent of a threat submission) are decoded, sanitised
    as text and re-encoded; any other base64 run is left as it is."""
    import base64
    token = match.group(0)
    try:
        decoded = base64.b64decode(token + "=" * (-len(token) % 4), validate=True).decode("utf-8")
    except Exception:
        return token
    if not ("From:" in decoded or "Subject:" in decoded or "@" in decoded):
        return token
    clean = sanitize_text(decoded)
    return base64.b64encode(clean.encode("utf-8")).decode("ascii")


ANY_B64_RE = re.compile(r"[A-Za-z0-9+/_-]{24,}={0,2}")
SCRUBBED_TOKEN = "c2FuaXRpc2VkLXRva2Vu"  # base64 of "sanitised-token"


def _decoded_tenant_text(token: str) -> str:
    """Decode a base64 or URL-safe base64 run (tracking links carry the tenant domain this way)."""
    import base64
    for alt in (None, b"-_"):
        try:
            raw = base64.b64decode(token + "=" * (-len(token) % 4), altchars=alt, validate=True)
        except Exception:
            continue
        return raw.decode("utf-8", errors="ignore")
    return ""


def _encodes_tenant(token: str) -> int:
    """Offset at which the run decodes to tenant text (a run can start with the alphanumerics of a
    percent-escape, which shifts the base64 alignment), or -1."""
    for offset in range(4):
        decoded = _decoded_tenant_text(token[offset:])
        if decoded and (TENANT_RE.search(decoded) or EMAIL_RE.search(decoded)):
            return offset
    return -1


def _scrub_encoded_tenant(match) -> str:
    token = match.group(0)
    offset = _encodes_tenant(token)
    if offset < 0:
        return token
    return token[:offset] + SCRUBBED_TOKEN


def sanitize_text(text: str) -> str:
    text = EMAIL_RE.sub("user@" + SANITISED_DOMAIN, text)
    text = TENANT_RE.sub(SANITISED_DOMAIN, text)
    text = B64_RE.sub(_sanitize_b64_mail, text)
    text = ANY_B64_RE.sub(_scrub_encoded_tenant, text)
    text = GUID_RE.sub(_placeholder_guid, text)
    # Capture tags carry the capture time (a FS-GM-CAP prefix plus a timestamp); keep the prefix only.
    text = re.sub(r"(FS-GM-(?:CAP|LIVE|PROBE)) \d{8}-\d{6}", r"\1 <capture-tag>", text)
    # Dates in the 2025-2027 capture window are replaced by a fixed sample day outside it (the offline leak check rejects those years).
    text = ISO_DATE_RE.sub(SAMPLE_DAY, text)
    text = COMPACT_DATE_RE.sub("20240115", text)
    text = IPV4_RE.sub(lambda m: m.group(0) if _doc_ip(m.group(0)) else "192.0.2.10", text)
    # Threading metadata is opaque base64 and carries no test value; mask it.
    text = re.sub(r'("conversationIndex": ")[^"]*(")', r"\g<1>AQHPLACEHOLDER==\g<2>", text)
    return text


def sanitize(obj):
    return json.loads(sanitize_text(json.dumps(obj, indent=2, default=str)))


RECORDS: list = []  # one {op, version, status, ref} per call; written to docs/live-record.json
PHASE = ["call"]     # "call" for the capture matrix, "error" for the error probes


def _status_of(text: str) -> str:
    """Graph error code of a failed call (the token before the first colon), else the raw token."""
    head = str(text).strip().split(":", 1)[0].strip()
    return "error:" + (head[:60] or "unknown")


def _execute(c, op: str, params: dict):
    """Run one operation at VERSION; return (ok, data_or_error). Data is the ExecuteResult.data.
    Every call is appended to RECORDS (status only: no params, no payloads)."""
    try:
        res = c.connectors.execute(CONNECTOR, op, version=VERSION, config=CONFIG_NAME, params=params)
    except Exception as exc:  # the captured error is the evidence
        message = str(exc)[:1000]
        RECORDS.append({"op": op, "version": VERSION, "status": _status_of(message),
                        "ref": f"{PHASE[0]}-{len(RECORDS) + 1:03d}"})
        return False, message
    if not res.ok:
        message = str(getattr(res, "message", None) or getattr(res, "status", "failed"))[:1000]
        RECORDS.append({"op": op, "version": VERSION, "status": _status_of(message),
                        "ref": f"{PHASE[0]}-{len(RECORDS) + 1:03d}"})
        return False, message
    RECORDS.append({"op": op, "version": VERSION, "status": "success",
                    "ref": f"{PHASE[0]}-{len(RECORDS) + 1:03d}"})
    return True, getattr(res, "data", res)


def write_record(sanitised_path: Path, scratch_path: Path) -> None:
    """docs/live-record.json holds op, version, status and ref only (no timestamps, no tenant
    data). The timestamped copy stays in the gitignored scratch folder."""
    rows = [{"op": r["op"], "version": r["version"], "status": r["status"], "ref": r["ref"]}
            for r in RECORDS]
    sanitised_path.parent.mkdir(parents=True, exist_ok=True)
    sanitised_path.write_text(json.dumps(rows, indent=2) + "\n")
    scratch_path.parent.mkdir(parents=True, exist_ok=True)
    stamped = [dict(r, captured_at=time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())) for r in rows]
    scratch_path.write_text(json.dumps(stamped, indent=2) + "\n")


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
                      ("C", "Capture message C (move, delete)."),
                      ("D", "Capture message D (bulk delete).")):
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
    if len(ids) != 4:
        sys.exit(f"seeded messages not delivered after wait: found {len(ids)} of 4")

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

    capture_v16(c, mailbox, sender, tag)
    capture_v301(c, mailbox, sender, ids)
    PHASE[0] = "error"
    capture_errors(c, mailbox, sender, ids)


# -- 1.6.0 operations: message headers, attachments, inbox rules, error mocks -------------

ATTACHMENT_SEED_SUBJECT = "{0} attachments"
REFERENCE_URL = "https://files.example.test/shared-plan.docx"
FILE_BYTES = b"Invoice 2026: pay acme 420"


def _seed_draft(subject: str, attachments: list, mailbox: str, sender: str) -> str:
    """Create a draft with the given attachments in the sender's mailbox, send it, and return its
    id in the test Inbox (Graph delivers the sent copy there)."""
    draft = {"subject": subject,
             "body": {"contentType": "Text", "content": "Attachment capture message."},
             "toRecipients": [{"emailAddress": {"address": mailbox}}],
             "attachments": attachments}
    ok, created = _execute(c_global[0], "execute_api_request", {
        "endpoint": f"/v1.0/users/{sender}/messages", "method": "POST", "payload": draft})
    if not ok:
        sys.exit(f"attachment seed draft failed: {created}")
    ok, sent = _execute(c_global[0], "execute_api_request", {
        "endpoint": f"/v1.0/users/{sender}/messages/{created['id']}/send", "method": "POST"})
    if not ok:
        sys.exit(f"attachment seed send failed: {sent}")
    found = _wait_delivered(c_global[0], mailbox, [subject], "Inbox")
    if subject not in found:
        sys.exit("attachment seed message not delivered")
    return found[subject]


def _attachment_seed(tag: str, mailbox: str, sender: str) -> tuple:
    """Two seeded messages: one with a file attachment, one with an item attachment.
    Returns (file_message_id, item_message_id)."""
    import base64
    # A reference attachment cannot be created on the lab tenant through Graph: a draft or sendMail
    # carrying one is refused with UnableToDeserializePostBody. Reference attachments are therefore
    # covered offline only (see tests/test_new_ops.py) and this message carries a file alone.
    files = [
        {"@odata.type": "#microsoft.graph.fileAttachment", "name": "invoice-2026.txt",
         "contentType": "text/plain", "contentBytes": base64.b64encode(FILE_BYTES).decode()}]
    items = [
        {"@odata.type": "#microsoft.graph.itemAttachment", "name": "Forwarded note",
         "item": {"@odata.type": "#microsoft.graph.message", "subject": "Forwarded note",
                  "body": {"contentType": "Text", "content": "Note body."}}}]
    file_id = _seed_draft(ATTACHMENT_SEED_SUBJECT.format(tag), files, mailbox, sender)
    item_id = _seed_draft(ATTACHMENT_SEED_SUBJECT.format(tag) + " item", items, mailbox, sender)
    return file_id, item_id


c_global: list = [None]


def capture_v16(c, mailbox: str, sender: str, tag: str) -> None:
    """Run every 1.6.0 operation that succeeds on the lab tenant and save its capture."""
    c_global[0] = c
    att_id_msg, item_msg = _attachment_seed(tag, mailbox, sender)

    p = {"user_id": mailbox, "message_id": att_id_msg}
    ok, data = _execute(c, "get_message", p)
    _save("get_message", p, ok, data)

    p = {"user_id": mailbox, "message_id": att_id_msg}
    ok, listing = _execute(c, "list_attachments", p)
    _save("list_attachments", p, ok, listing)
    by_type = {}
    for att in (listing if ok else []):
        by_type.setdefault(att.get("@odata.type"), att)

    kinds = {"file": "#microsoft.graph.fileAttachment", "item": "#microsoft.graph.itemAttachment"}
    p_item = {"user_id": mailbox, "message_id": item_msg}
    ok, item_listing = _execute(c, "list_attachments", p_item)
    for att in (item_listing if ok else []):
        by_type.setdefault(att.get("@odata.type"), att)
        by_type[att.get("@odata.type")] = dict(att, _msg=item_msg)
    for kind, odata in kinds.items():
        att = by_type.get(odata)
        if not att:
            print(f"  get_attachment ({kind}) skipped: no such attachment")
            continue
        msg = att.get("_msg", att_id_msg)
        p = {"user_id": mailbox, "message_id": msg, "attachment_id": att["id"]}
        ok, data = _execute(c, "get_attachment", p)
        name = "get_attachment" if kind == "file" else f"get_attachment--{kind}"
        _save_named(name, "get_attachment", p, ok, data)

    rule_payload = {"displayName": f"{tag} forward", "sequence": 90, "isEnabled": True,
                    "conditions": {"subjectContains": [tag]},
                    "actions": {"forwardTo": [{"emailAddress": {"address": sender}}]}}
    ok, rule = _execute(c, "execute_api_request", {
        "endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules", "method": "POST",
        "payload": rule_payload})
    if not ok:
        sys.exit(f"rule seed failed: {rule}")
    rule_id = rule["id"]

    p = {"user_id": mailbox}
    ok, data = _execute(c, "list_inbox_rules", p)
    _save("list_inbox_rules", p, ok, data)

    p = {"user_id": mailbox}
    ok, data = _execute(c, "list_inbox_rule_choices", p)
    _save("list_inbox_rule_choices", p, ok, data)

    p = {"user_id": mailbox, "rule_id": rule_id}
    ok, data = _execute(c, "delete_inbox_rule", p)
    _save("delete_inbox_rule", p, ok, data)


def capture_v301(c, mailbox: str, sender: str, ids: dict) -> None:
    """3.0.x operations: the mailbox and folder pickers, and bulk delete (the Purge playbook's op)."""
    p = {}
    ok, data = _execute(c, "list_mailbox_users", p)
    _save("list_mailbox_users", p, ok, data)

    p = {"user_id": mailbox}
    ok, data = _execute(c, "list_mail_folder_paths", p)
    _save("list_mail_folder_paths", p, ok, data)

    # Bulk delete a probe copy this run seeded (D). The second entry names the same message again,
    # so the Graph DELETE returns 404 inside Error_List and the rest of the call still runs.
    target = {"user_id": mailbox, "message_id": ids["D"]}
    p = {"user_list": [target, dict(target)]}
    ok, data = _execute(c, "delete_messages_bulk", p)
    _save("delete_messages_bulk", p, ok, data)


def _save_named(name: str, op: str, params: dict, ok: bool, payload) -> None:
    """Save a capture under a file name that differs from the operation (extra variants)."""
    FIXTURES.mkdir(parents=True, exist_ok=True)
    record = {"operation": op, "connector": CONNECTOR, "version": VERSION, "params": params, "ok": ok}
    record["data" if ok else "error"] = payload
    (FIXTURES / f"{name}.json").write_text(json.dumps(sanitize(record), indent=2, default=str) + "\n")
    print(f"  {name:28s} {'OK' if ok else 'ERR'}  {str(payload)[:140]}")


# Live error mocks: each operation is called once with an identifier that does not exist (or an
# input Graph refuses), and the error text Graph returned is saved under fixtures/live/errors.
ERROR_CALLS = {
    "get_folders": lambda m, s, i: {"user_id": "nobody.example.test@example.test"},
    "get_child_folders": lambda m, s, i: {"user_id": m, "source_folder": "Folder ID", "folder_id": "AAMk-no-such-folder", "limit": 5},
    "get_unread_emails": lambda m, s, i: {"user_id": "nobody.example.test@example.test", "source": "Folder Path", "folder_id": "Inbox", "limit": 5, "mark_as_read": False, "parse_inline": False, "save_email": False},
    "search_emails": lambda m, s, i: {"user_id": "nobody.example.test@example.test", "source": "Folder Path", "folder_id": "Inbox", "search": "x", "limit": 5, "mark_read": False, "parse_inline": False},
    "get_message": lambda m, s, i: {"user_id": m, "message_id": i["D"]},
    "list_attachments": lambda m, s, i: {"user_id": m, "message_id": i["D"]},
    "get_attachment": lambda m, s, i: {"user_id": m, "message_id": i["A"], "attachment_id": "AAMk-no-such-attachment"},
    "list_inbox_rules": lambda m, s, i: {"user_id": "nobody.example.test@example.test"},
    "delete_inbox_rule": lambda m, s, i: {"user_id": m, "rule_id": "AQAA-no-such-rule"},
    "move_email": lambda m, s, i: {"user_id": m, "destination_folder": "Folder Path", "folder_id": "Archive", "message_id": i["D"]},
    "copy_email": lambda m, s, i: {"user_id": m, "destination_folder": "Folder Path", "folder_id": "Archive", "message_id": i["D"]},
    "delete_email": lambda m, s, i: {"user_id": m, "source": "Folder Path", "folder_id": "Inbox", "message_id": i["D"]},
    "send_email": lambda m, s, i: {"from": s, "body_type": "Rich Text", "subject": "x", "body": "x", "to_recipients": "not-an-address", "cc_recipients": "", "bcc_recipients": "", "iri_list": "", "flag": "Not Flagged", "importance": "Normal"},
    "forward_email": lambda m, s, i: {"from_recipients": m, "to_recipients": s, "message_id": i["D"], "body": "x"},
    "send_email_as_reply": lambda m, s, i: {"from_recipients": m, "message_id": i["D"], "to": s, "body": "x"},
    "create_email_threat_submission": lambda m, s, i: {"input": "Email Content Threat Submission", "@odata.type": "#microsoft.graph.security.emailContentThreatSubmission", "category": "Not Junk", "recipientEmailAddress": m, "fileContent": "x"},
    "get_email_categories": lambda m, s, i: {"user_id": m, "message_id": i["D"]},
    "add_email_category": lambda m, s, i: {"user_id": m, "message_id": i["D"], "category": "FS-GM-Capture"},
    "remove_email_category": lambda m, s, i: {"user_id": m, "message_id": i["D"], "category": "FS-GM-Capture"},
    "execute_api_request": lambda m, s, i: {"endpoint": f"/v1.0/users/{m}/no-such-resource", "method": "GET"},
    "list_mail_folder_paths": lambda m, s, i: {"user_id": "nobody.example.test@example.test"},
    "list_inbox_rule_choices": lambda m, s, i: {"user_id": "nobody.example.test@example.test"},
    "delete_messages_bulk": lambda m, s, i: {"user_list": [{"user_id": m, "message_id": i["D"]}]},
}
# Operations with no Graph call on the failure path (they read the platform, not Graph).
NO_GRAPH_ERROR = {"get_email_templates": "reads FortiSOAR email templates; no Graph call to fail"}


def capture_errors(c, mailbox: str, sender: str, ids: dict) -> None:
    FIXTURES_ERR = FIXTURES / "errors"
    FIXTURES_ERR.mkdir(parents=True, exist_ok=True)
    for op, build in ERROR_CALLS.items():
        params = build(mailbox, sender, ids)
        ok, data = _execute(c, op, params)
        if ok and op == "delete_messages_bulk" and data and data.get("Error_List"):
            data = data["Error_List"][0].get("error_msg", "")  # the failure is reported in Error_List
            ok = False
        if ok:
            print(f"  {op:28s} EXPECTED AN ERROR, got success; no error mock saved")
            continue
        record = {"operation": op, "connector": CONNECTOR, "version": VERSION, "params": params,
                  "ok": False, "error": data}
        if op == "delete_messages_bulk":
            record["reported_in"] = "Error_List"  # per-item failure: the call succeeds, the error is data
        (FIXTURES_ERR / f"{op}.json").write_text(json.dumps(sanitize(record), indent=2, default=str) + "\n")
        print(f"  {op:28s} ERR   {str(data)[:140]}")
    # 403: the lab app holds no Calendars permission, so a calendar read is refused by Graph.
    params = {"endpoint": f"/v1.0/users/{mailbox}/calendars", "method": "GET"}
    ok, data = _execute(c, "execute_api_request", params)
    if not ok:
        record = {"operation": "execute_api_request", "connector": CONNECTOR, "version": VERSION,
                  "params": params, "ok": False, "error": data, "error_class": "403"}
        (FIXTURES_ERR / "execute_api_request--403.json").write_text(json.dumps(sanitize(record), indent=2, default=str) + "\n")
        print(f"  {'execute_api_request 403':28s} ERR   {str(data)[:140]}")
    record = {"operation": "get_email_templates", "connector": CONNECTOR, "version": VERSION,
              "params": {}, "ok": False, "error": None, "no_graph_error": NO_GRAPH_ERROR["get_email_templates"]}
    (FIXTURES_ERR / "get_email_templates.json").write_text(json.dumps(record, indent=2) + "\n")


# Error classes the lab tenant does not produce on demand. Each op gets a synthetic mock with the
# Graph error code documented for that class, labelled "synthetic", and the same params as its live
# error mock. A replay test checks that the connector maps the class (tests/test_contract.py).
SYNTHETIC_CLASSES = {
    "401": ("InvalidAuthenticationToken", "Access token is invalid.", "Graph documents this for an expired or invalid token; the lab app's token is valid, so it is not produced live."),
    "429": ("ApplicationThrottled", "Too many requests. Retry after the Retry-After interval.", "Graph documents this for throttled application requests; not produced live on the lab tenant."),
}


def write_synthetic_classes() -> None:
    FIXTURES_ERR = FIXTURES / "errors"
    for op_file in sorted(FIXTURES_ERR.glob("*.json")):
        if "--" in op_file.stem:
            continue
        live = json.loads(op_file.read_text())
        if live.get("no_graph_error"):
            continue  # no Graph call on the failure path, so no Graph error class applies
        for klass, (code, message, basis) in SYNTHETIC_CLASSES.items():
            record = {"operation": live["operation"], "connector": CONNECTOR, "version": VERSION,
                      "params": live["params"], "ok": False, "error": f"{code}: {message}",
                      "error_class": klass, "synthetic": True, "basis": basis}
            if live.get("reported_in"):
                record["reported_in"] = live["reported_in"]
            (FIXTURES_ERR / f"{live['operation']}--{klass}.json").write_text(
                json.dumps(record, indent=2) + "\n")


def sanitize_check() -> int:
    bad = []
    for path in sorted(FIXTURES.glob("**/*.json")):
        text = path.read_text()
        if EMAIL_RE.search(text.replace("user@" + SANITISED_DOMAIN, "")) or TENANT_RE.search(text):
            bad.append(path.name)
            continue
        # encoded runs: a tenant or address inside base64 is a leak too
        if any(_encodes_tenant(token) >= 0 for token in ANY_B64_RE.findall(text)):
            bad.append(path.name)
    if bad:
        print("sanitize-check FAILED:", ", ".join(bad))
        return 1
    print("sanitize-check ok:", len(list(FIXTURES.glob("**/*.json"))), "fixtures")
    return 0


def main(argv: list[str]) -> int:
    if not argv:
        print(__doc__)
        return 2
    cmd = argv[0]
    if cmd == "capture":
        env_path = argv[argv.index("--env") + 1]
        capture(env_path)
        write_synthetic_classes()
        write_record(ROOT / "docs" / "live-record.json", ROOT.parent.parent / "Miscellaneous" / "fortisoar" / "scratch" / "live-record-graph-mail.json")
        return sanitize_check()
    if cmd == "sanitize-check":
        return sanitize_check()
    print(__doc__)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
