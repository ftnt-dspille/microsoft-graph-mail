#!/usr/bin/env python3
"""Set up the Data Ingestion Wizard for the connector on one box, with the schedule left DISABLED.

The wizard's writes (the per-configuration collection, the cloned playbooks, the periodic task and the
data-import record) come from pyfsr's ensure_ingestion: idempotent, so a second run changes nothing.
The schedule is created disabled. Enable it in the Data Ingestion screen when a poller is wanted.

The mailbox and folder are not set here: the wizard's Start form takes Mailbox (UPN) and Folder, so
enter the test mailbox there before the live run.

Environment (read at run time, never printed):
  PYFSR_INSTANCE  pyfsr instance alias of the FortiSOAR box (required)
  LIVE_CONFIG     connector configuration name (default "M365 Lab")

Usage (through make): make ingestion-setup INSTANCE=<alias> LIVE_ENV=<envrun file>
"""
from __future__ import annotations

import json
import os
import sys

CONNECTOR = "microsoft-graph-mail-v2"
CRON = "*/15 * * * *"  # the cadence once enabled; the schedule is created disabled


def config_name() -> str:
    return os.environ.get("LIVE_CONFIG") or "M365 Lab"


def client():
    from pyfsr import FortiSOAR

    return FortiSOAR.from_env()


def main() -> int:
    if not os.environ.get("PYFSR_INSTANCE"):
        print("set PYFSR_INSTANCE to the box alias", file=sys.stderr)
        return 2
    c = client()
    result = c.connectors.ensure_ingestion(CONNECTOR, config=config_name(), cron=CRON, enabled=False)
    status = c.connectors.ingestion_status(CONNECTOR, config=config_name(), live_schedule=True)
    print(json.dumps({"existed": result.existed, "configured": status.configured,
                      "schedule_enabled": status.schedule_enabled}))
    return 0 if status.configured and status.schedule_enabled is False else 1


if __name__ == "__main__":
    raise SystemExit(main())
