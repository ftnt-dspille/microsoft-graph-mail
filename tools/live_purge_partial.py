#!/usr/bin/env python3
"""Live proof of the purge partial close-out, the one branch live.yaml cannot express.

The Purge Reported Phishing Mail run pauses at its approval gate. While it waits, this script deletes one
of the two probe copies it seeded, then approves, so the bulk delete reports that copy as not found and the
run takes the partial close-out. Everything else runs through live.yaml.

Usage (through make, which loads the credentials with envrun):
    make purge-partial INSTANCE=<pyfsr-alias> LIVE_ENV=<envrun file>
Needs scratch/seed.json (make seed first). Exit status 1 when the run did not reach "Close Out Partial".
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))

import live_runs  # noqa: E402  (shared purge helpers: seed copies, await copies, the partial run)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--instance", default=os.environ.get("PYFSR_INSTANCE", ""))
    args = ap.parse_args(argv)
    if not args.instance:
        ap.error("needs --instance or PYFSR_INSTANCE (no default box)")
    seed_path = ROOT / "scratch" / "seed.json"
    if not seed_path.is_file():
        print("purge-partial: no scratch/seed.json; run make seed first", file=sys.stderr)
        return 2
    seed = json.loads(seed_path.read_text(encoding="utf-8"))
    mailbox = os.environ["M365_TEST_USER_UPN"]
    sender = os.environ["M365_GRAPH_MAIL_SENDER"]
    os.environ["PYFSR_INSTANCE"] = args.instance
    c = live_runs.client()
    subject = "%s partial" % seed["tag"]
    live_runs._seed_copies(c, sender, mailbox, subject, 2)
    live_runs._await_copies(c, mailbox, subject, 2)
    rows: list = []
    live_runs._purge_partial(c, sender, mailbox, subject, seed["alert_id"], rows)
    ok = bool(rows) and rows[0]["live"]
    print("purge-partial: %s (reached %s, status %s)" % (
        "LIVE" if ok else "NOT-PROVEN", live_runs.BRANCH_STEPS["purge-partial"], rows[0]["status"] if rows else "none"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
