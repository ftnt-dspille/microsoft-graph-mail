#!/usr/bin/env python3
"""Seed (or remove) a malicious-looking inbox rule on the lab test mailbox, for the
mailbox-rule forensics use case.

The rule forwards mail matching a subject keyword to an internal address and stops
processing further rules, which is the post-compromise pattern the playbook hunts.
It is created through the box's installed connector (execute_api_request POST on
/mailFolders/inbox/messageRules), so the seed and the remediation use the same path.

Usage:
  seed_mailbox_rule.py seed   --env /path/to/.env.m365   # create the rule (idempotent by name)
  seed_mailbox_rule.py remove --env /path/to/.env.m365   # delete seeded rules by name

Env keys read (never printed): M365_TEST_USER_UPN (the mailbox), M365_GRAPH_MAIL_SENDER
(used as the forward target so nothing leaves the tenant). PYFSR_INSTANCE selects the box.
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from live_runs import client, load_env, CONNECTOR, CONFIG_NAME  # noqa: E402

RULE_NAME = "FS-GM-SEED forward invoices"


def _rules(c, mailbox):
    res = c.connectors.execute(CONNECTOR, "execute_api_request", config=CONFIG_NAME, params={
        "endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules", "method": "GET"})
    return (res.data or {}).get("value", [])


def seed(c, mailbox, target):
    if any(r.get("displayName") == RULE_NAME for r in _rules(c, mailbox)):
        print("rule already present:", RULE_NAME)
        return
    body = {
        "displayName": RULE_NAME,
        "sequence": 2,
        "isEnabled": True,
        "conditions": {"subjectContains": ["invoice"]},
        "actions": {"forwardTo": [{"emailAddress": {"address": target}}], "stopProcessingRules": True},
    }
    res = c.connectors.execute(CONNECTOR, "execute_api_request", config=CONFIG_NAME, params={
        "endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules", "method": "POST", "payload": body})
    print("created rule:", (res.data or {}).get("id"), RULE_NAME)


def remove(c, mailbox):
    for rule in _rules(c, mailbox):
        if rule.get("displayName") == RULE_NAME:
            c.connectors.execute(CONNECTOR, "execute_api_request", config=CONFIG_NAME, params={
                "endpoint": f"/v1.0/users/{mailbox}/mailFolders/inbox/messageRules/{rule['id']}",
                "method": "DELETE"})
            print("removed rule:", rule["id"])


def main(argv):
    p = argparse.ArgumentParser()
    p.add_argument("action", choices=["seed", "remove"])
    p.add_argument("--env", required=True)
    args = p.parse_args(argv)
    env = load_env(args.env)
    mailbox = env["M365_TEST_USER_UPN"]
    c = client()
    if args.action == "seed":
        seed(c, mailbox, env["M365_GRAPH_MAIL_SENDER"])
    else:
        remove(c, mailbox)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
