#!/usr/bin/env python3
"""Seed marker mail into test mailboxes (lab use only).

Sends a themed campaign (business-email-compromise, credential phishing and benign
notes) from one licensed mailbox to one or more test mailboxes, so mail search,
triage and eDiscovery have real items to find. Each body carries a unique run tag
(FS-E7E2-<timestamp>) so a search, a verify run and a cleanup can all key on it.

Environment (no secrets in this file):
  M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET   app registration (client credentials)
  M365_SEED_FROM   sender UPN, e.g. admin@contoso.example.com
  M365_SEED_TO     comma-separated recipient UPNs, e.g. user@example.com,other@example.com

The app needs Mail.Send and Mail.ReadWrite (application). Mail.Send as an application
permission can send as any licensed mailbox in the tenant; scope it with an Exchange
application access policy if the tenant is shared.

Usage:
  python3 tools/seed_mailboxes.py                  # send the campaign, then verify arrival
  python3 tools/seed_mailboxes.py --dry-run        # print the campaign, send nothing
  python3 tools/seed_mailboxes.py --verify --tag=FS-E7E2-20260101-1200
"""
import json
import os
import sys
import time
from datetime import datetime, timezone

import requests

GRAPH = "https://graph.microsoft.com/v1.0"

# (theme, subject, body). Bodies embed the tag and phrases a KQL search can hit.
CAMPAIGN = [
    ("bec", "Urgent: wire transfer instructions for Project Falcon",
     "Team,\n\nPlease process the attached wire today. Banking details below - "
     "this supersedes any earlier instructions.\nIBAN: DE00 0000 0000 0000 0000 00\n"
     "Reference: {tag}\n\nRegards,\nFinance"),
    ("phish", "Your password expires today - verify now",
     "Password expiry detected for your account.\nVerify immediately: "
     "https://portal-office-login.example.com/verify\nSupport ref: {tag}\n"
     "IT Service Desk"),
    ("bec", "Invoice #INV-2026-1147 - payment overdue",
     "Dear customer,\n\nInvoice INV-2026-1147 is 30 days overdue. Remit to the "
     "updated account to avoid service suspension.\nEscalation ref: {tag}\n"
     "Accounts Receivable"),
    ("benign", "Lunch Thursday?",
     "Want to grab lunch at the usual place Thursday noon? {tag}"),
    ("benign", "Sprint 42 notes attached",
     "Notes from today's sprint review are attached. Action items are in the "
     "tracker. {tag}"),
    ("benign", "Q3 pipeline review slides",
     "Slides for the Q3 pipeline review - comments welcome before Friday. {tag}"),
    ("phish", "Shared document: FY27 headcount plan",
     "A document was shared with you. Review and acknowledge access: "
     "https://files-share-365.example.com/d/FY27-headcount\nRef: {tag}"),
]


def require(name):
    value = os.environ.get(name, "")
    if not value:
        raise SystemExit(f"set {name} (see the header of this file)")
    return value


def token():
    r = requests.post(
        f"https://login.microsoftonline.com/{require('M365_TENANT_ID')}/oauth2/v2.0/token",
        data={"grant_type": "client_credentials", "client_id": require("M365_CLIENT_ID"),
              "client_secret": require("M365_CLIENT_SECRET"),
              "scope": "https://graph.microsoft.com/.default"}, timeout=60).json()
    if "access_token" not in r:
        raise SystemExit("token request failed: " + str(r.get("error")))
    return r["access_token"]


def send(headers, sender, recipient, subject, body):
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "Text", "content": body},
            "from": {"emailAddress": {"address": sender}},
            "toRecipients": [{"emailAddress": {"address": recipient}}],
        },
        "saveToSentItems": "false",
    }
    return requests.post(f"{GRAPH}/users/{sender}/sendMail",
                         headers={**headers, "Content-Type": "application/json"},
                         json=payload, timeout=120)


def count_arrived(headers, recipient, tag, tries):
    """Poll the inbox (newest 50) until every campaign message shows the tag, or tries run out."""
    arrived = 0
    for _ in range(tries):
        r = requests.get(f"{GRAPH}/users/{recipient}/mailFolders/inbox/messages",
                         headers=headers,
                         params={"$select": "subject,bodyPreview", "$top": 50,
                                 "$orderby": "receivedDateTime desc"}, timeout=60)
        if r.status_code == 200:
            arrived = sum(1 for m in r.json().get("value", []) if tag in (m.get("bodyPreview") or ""))
            if arrived >= len(CAMPAIGN):
                break
        time.sleep(5)
    return arrived


def main():
    argv = sys.argv[1:]
    recipients = [u.strip() for u in require("M365_SEED_TO").split(",") if u.strip()]
    sender = require("M365_SEED_FROM")
    tag = next((a.split("=", 1)[1] for a in argv if a.startswith("--tag=")), None)
    if tag is None:
        tag = "FS-E7E2-" + datetime.now(timezone.utc).strftime("%Y%m%d-%H%M")

    if "--dry-run" in argv:
        for to in recipients:
            for theme, subject, _ in CAMPAIGN:
                print(f"[dry] {to} <- {theme:6s} | {subject}")
        return

    headers = {"Authorization": "Bearer " + token()}
    if "--verify" not in argv:
        print(f"campaign tag: {tag} ({len(CAMPAIGN)} messages from {sender} to {len(recipients)} mailboxes)")
        ok = fail = 0
        for to in recipients:
            for theme, subject, body in CAMPAIGN:
                r = send(headers, sender, to, subject, body.format(tag=tag))
                if r.status_code in (200, 202):
                    ok += 1
                else:
                    fail += 1
                    print(f"  FAIL {to} <- {subject}: {r.status_code} {r.text[:120]}")
        print(f"sent: {ok} ok, {fail} failed")
    for to in recipients:
        got = count_arrived(headers, to, tag, tries=2 if "--verify" in argv else 8)
        print(f"verify {to}: {got}/{len(CAMPAIGN)} campaign messages in inbox (tag {tag})")


if __name__ == "__main__":
    main()
