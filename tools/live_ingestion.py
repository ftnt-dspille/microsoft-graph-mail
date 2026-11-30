#!/usr/bin/env python3
"""Live proof for the Data Ingestion Wizard collection: messages in a reported-mail folder become alerts.

Runs the wizard's own ingest path on one box (trigger_ingestion, the Trigger Ingestion Now button) and
checks the outcome against the mailbox itself (Search Emails, the connector's own operation) and against
the alerts module:

  C1 first pull       every message in the window becomes one alert, keyed on sourceId, and the
                      last-pull-time watermark advances
  C2 re-pull          nothing new: no new alert records, no duplicate sourceIds, the watermark advances
  C3 in-place update  one ingested message is marked read in the mailbox; the next pull refreshes its
                      alert in place (same record id, no duplicate), the description reads isRead: true,
                      and the analyst's own alert status is left alone. The message is restored to unread
                      afterwards and re-pulled.
  C4 mapping preview  the Data Mapping preview (env_setup) runs Return Sample and writes no alerts and
                      does not move the watermark

Nothing is printed except counts, statuses and pass/fail. Mailbox addresses and message ids stay in the
local evidence file (scratch/, gitignored). The schedule is never enabled here.

Environment (read at run time, never printed):
  PYFSR_INSTANCE  pyfsr instance alias of the FortiSOAR box (required)
  LIVE_CONFIG     connector configuration name (default "M365 Lab")
  LIVE_MAILBOX    the test mailbox UPN the wizard reads (required; also entered in the wizard's Start form)
  LIVE_FOLDER     the folder the wizard reads (default "Inbox")
  LIVE_INGEST_EVIDENCE  local evidence file (default scratch/ingestion-evidence.json)

The mailbox must hold at least one unread message in the folder, seeded before the run (for example with
tools/seed_mailboxes.py). C3 needs a message that is still inside the window (lastModifiedDateTime moves when its read state
changes): see the release notes. The window filter is not yet live-verified; C3 is its proof.

Run through make: make ingestion INSTANCE=<alias> LIVE_ENV=<envrun file>
"""
from __future__ import annotations

import json
import os
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
CONNECTOR = "microsoft-graph-mail-v2"
LABEL = "Microsoft Graph Mail v2"
CONFIG_DEFAULT = "M365 Lab"
OK_RUN = {"Succeeded", "finished"}
FETCH = f"> {LABEL} > Fetch"
MACRO_STEM = "MicrosoftGraphMailv2LastPullTime_"
BACKFILL_DAYS = 7
MAX_ITEMS = 500
WAIT_S = 900
EVIDENCE = Path(os.environ.get("LIVE_INGEST_EVIDENCE") or REPO / "scratch" / "ingestion-evidence.json")


def _stamp(shift_days: int = 0) -> str:
    t = datetime.now(timezone.utc) + timedelta(days=shift_days)
    return t.strftime("%Y-%m-%dT%H:%M:%SZ")


def _graph_key(mailbox: str, message: dict) -> str:
    """The sourceId the Create Record Jinja writes: '<mailbox>:<internetMessageId>', else '<mailbox>:<Graph id>'."""
    key = str(message.get("internetMessageId") or "").strip() or str(message.get("id"))
    return f"{mailbox.strip().lower()}:{key}"


class Harness:
    def __init__(self, client, mailbox: str, folder: str):
        self.c = client
        self.config = os.environ.get("LIVE_CONFIG") or CONFIG_DEFAULT
        self.mailbox = mailbox
        self.folder = folder
        self.version = self.c.connectors.resolve_version(CONNECTOR)
        status = self.c.connectors.ingestion_status(CONNECTOR, config=self.config, live_schedule=True)
        if not status.configured:
            raise SystemExit("ingestion is not set up for this configuration: run make ingestion-setup first")
        self.status = status
        self.macro = MACRO_STEM + status.playbooks.fetch.uuid.replace("-", "_")
        self.checks: list[dict] = []
        self.runs: list[dict] = []
        self.evidence: dict = {"connector": CONNECTOR, "version": self.version, "config": self.config,
                               "started": _stamp(), "checks": [], "runs": []}

    # --- reads -------------------------------------------------------------------------------
    def graph(self, op: str, **params):
        out = self.c.connectors.execute(CONNECTOR, op, version=self.version, config=self.config, params=params)
        status = str(getattr(out, "status", None) or "Success").lower()
        if status != "success":
            raise SystemExit(f"{op} refused: {getattr(out, 'message', None) or status}")
        return getattr(out, "data", out)

    def messages_since(self, stamp: str) -> list[dict]:
        """The messages the playbook's window reads (the same search, the same window)."""
        return self.graph("search_emails", user_id=self.mailbox, source="Folder Path", folder_id=self.folder,
                          odata_query=f"$filter=lastModifiedDateTime ge {stamp}", limit=MAX_ITEMS,
                          mark_read=False, parse_inline=False, download_attachments=False) or []

    def watermark(self) -> str | None:
        try:
            return self.c.wf_tools.dynamic_variable(self.macro)
        except Exception:  # noqa: BLE001 - a missing variable is the cold-start state
            return None

    def alerts(self) -> list[dict]:
        resp = self.c.get("/api/3/alerts", params={"source": LABEL, "$limit": 1000})
        total = int(resp.get("hydra:totalItems") or 0)
        members = resp.get("hydra:member") or []
        if total > len(members):
            raise SystemExit(f"more than {len(members)} alerts from {LABEL}: raise the page size in the harness")
        return [a for a in members if a.get("source") == LABEL]

    @staticmethod
    def by_source_id(alerts: list[dict]) -> dict[str, list[dict]]:
        out: dict[str, list[dict]] = {}
        for a in alerts:
            out.setdefault(str(a.get("sourceId")), []).append(a)
        return out

    @staticmethod
    def rec_id(alert: dict) -> str:
        return str(alert.get("uuid") or str(alert.get("@id", "")).rsplit("/", 1)[-1])

    # --- writes the checks perform -----------------------------------------------------------
    def trigger_and_wait(self, label: str) -> dict:
        started = time.time()
        task = self.c.connectors.trigger_ingestion(CONNECTOR, config=self.config)
        task_id = task.get("task_id") if isinstance(task, dict) else getattr(task, "task_id", None)
        node = self.c.playbooks.wait_for_task(task_id, timeout=WAIT_S, poll_interval=5)
        rec = {"label": label, "task_id": task_id, "status": getattr(node, "status", None),
               "seconds": round(time.time() - started, 1)}
        self.runs.append(rec)
        self.evidence["runs"].append(rec)
        return rec

    def check(self, name: str, ok: bool, **detail) -> None:
        row = {"check": name, "ok": bool(ok), **detail}
        self.evidence["checks"].append(row)
        print(("PASS " if ok else "FAIL ") + name + " " + json.dumps(detail, default=str, sort_keys=True))

    # --- the checks --------------------------------------------------------------------------
    def run(self) -> int:
        st = self.status
        self.check("preflight: schedule is disabled", st.schedule_enabled is False and st.configured,
                   version=self.version, configured=st.configured, schedule_enabled=st.schedule_enabled)
        before = self.alerts()
        base_keys = {str(a.get("sourceId")) for a in before}
        wm0 = self.watermark()
        window1 = wm0 or _stamp(shift_days=-BACKFILL_DAYS)
        expected1 = {_graph_key(self.mailbox, m) for m in self.messages_since(window1)}

        # C1 first pull
        r1 = self.trigger_and_wait("pull")
        after1 = self.alerts()
        by1 = self.by_source_id(after1)
        new1 = set(by1) - base_keys
        dups1 = sum(1 for v in by1.values() if len(v) > 1)
        wm1 = self.watermark()
        self.check("C1 pull creates one alert per message in the window",
                   r1["status"] in OK_RUN and expected1 <= set(by1) and dups1 == 0
                   and new1 == (expected1 - base_keys) and wm1 is not None and (wm0 is None or wm1 > wm0),
                   run=r1["task_id"], run_status=r1["status"], messages_in_window=len(expected1),
                   alerts_before=len(before), alerts_after=len(after1), alerts_new=len(new1),
                   duplicate_source_ids=dups1, watermark_before=wm0, watermark_after=wm1, window_from=window1)

        # C2 re-pull with nothing new
        expected2 = {_graph_key(self.mailbox, m) for m in self.messages_since(wm1)}
        n2 = len(after1)
        r2 = self.trigger_and_wait("re-pull")
        after2 = self.alerts()
        by2 = self.by_source_id(after2)
        dups2 = sum(1 for v in by2.values() if len(v) > 1)
        wm2 = self.watermark()
        self.check("C2 re-pull creates no duplicates and advances the watermark",
                   r2["status"] in OK_RUN and dups2 == 0 and len(after2) - n2 == len(set(by2) - set(by1))
                   and wm2 is not None and wm2 > wm1,
                   run=r2["task_id"], run_status=r2["status"], messages_in_window=len(expected2),
                   alerts_before=n2, alerts_after=len(after2), duplicate_source_ids=dups2,
                   watermark_before=wm1, watermark_after=wm2)

        # C3 in-place update, then C4 mapping preview
        self.check_in_place(by2)
        self.check_preview(self.alerts(), self.watermark())

        self.evidence["finished"] = _stamp()
        EVIDENCE.parent.mkdir(parents=True, exist_ok=True)
        EVIDENCE.write_text(json.dumps(self.evidence, indent=2, default=str))
        failed = [c["check"] for c in self.evidence["checks"] if not c["ok"]]
        print(f"evidence: {EVIDENCE}")
        return 1 if failed else 0

    def _patch_read(self, graph_id: str, is_read: bool) -> None:
        self.graph("execute_api_request", endpoint=f"/v1.0/users/{self.mailbox}/messages/{graph_id}",
                   method="PATCH", payload={"isRead": is_read})

    def check_in_place(self, by_key: dict[str, list[dict]]) -> None:
        # One unread message the wizard ingested; its Graph id is in the alert's sourcedata.
        target = None
        for key, alerts in by_key.items():
            if len(alerts) != 1:
                continue
            data = alerts[0].get("sourcedata") or {}
            if isinstance(data, str):
                try:
                    data = json.loads(data)
                except ValueError:
                    data = {}
            if data.get("id") and data.get("isRead") is False:
                target = (key, alerts[0], str(data["id"]))
                break
        if target is None:
            self.check("C3 in-place update", False, reason="no unread ingested message to update")
            return
        key, alert, graph_id = target
        rec_id = self.rec_id(alert)
        analyst = "Investigating"
        self.c.alerts.update(rec_id, {"status": analyst})
        try:
            self._patch_read(graph_id, True)
            r3 = self.trigger_and_wait("in-place update")
            cur = self.c.alerts.get(rec_id, resolve_picklists=True)
            same = [a for a in self.alerts() if str(a.get("sourceId")) == key]
            text = cur.get("description") or ""
            self.check("C3 in-place update keeps the record, the analyst status and shows isRead: true",
                       r3["status"] in OK_RUN and len(same) == 1 and self.rec_id(same[0]) == rec_id
                       and "isRead: true" in text and cur.get("status") == analyst,
                       run=r3["task_id"], run_status=r3["status"], matching_alerts=len(same),
                       record_id_same=bool(same) and self.rec_id(same[0]) == rec_id,
                       analyst_status_after=cur.get("status"), isread_in_description="isRead: true" in text)
        finally:
            self._patch_read(graph_id, False)
        r4 = self.trigger_and_wait("restore")
        cur = self.c.alerts.get(rec_id, resolve_picklists=True)
        self.check("C3 restore: the message is unread again and the alert follows",
                   r4["status"] in OK_RUN and "isRead: false" in (cur.get("description") or ""),
                   run=r4["task_id"], run_status=r4["status"], alert_status_after=cur.get("status"))

    def check_preview(self, alerts_before: list[dict], wm_before: str | None) -> None:
        """Data Mapping preview: the ingest playbook fires with request.env_setup (as the wizard does)."""
        ingest_uuid = self.st_ingest_uuid()
        resp = self.c.post(f"/api/triggers/1/notrigger/{ingest_uuid}", data={"request": {"env_setup": True}})
        tid = resp.get("task_id") or (resp.get("task_ids") or [None])[0]
        node = self.c.playbooks.wait(tid, timeout=WAIT_S, interval=5)
        tree = self.c.playbooks.run_tree(tid)
        status = getattr(node, "status", None) or getattr(tree, "status", None)
        steps = {}
        try:
            steps = self.c.playbooks.run_env(str(tree.pk)).steps
        except Exception:  # noqa: BLE001 - step results need debug logging; the step names still come back
            steps = {}
        raw = steps.get("Return Sample").result if steps.get("Return Sample") else None
        sample = raw.get("sample") if isinstance(raw, dict) else None
        after = self.alerts()
        wm_after = self.watermark()
        create_status = steps.get("Create Record").status if steps.get("Create Record") else "not run"
        sample_ok = isinstance(sample, dict) and bool(sample.get("subject") or sample.get("internetMessageId"))
        self.check("C4 mapping preview returns a sample, skips Create Record, moves nothing",
                   status in OK_RUN and sample_ok and create_status in ("not run", "skipped")
                   and len(after) == len(alerts_before) and wm_after == wm_before,
                   run=tid, run_status=status, sample_returned=sample_ok, create_record_step=create_status,
                   alerts_before=len(alerts_before), alerts_after=len(after),
                   watermark_before=wm_before, watermark_after=wm_after)

    def st_ingest_uuid(self) -> str:
        return self.status.playbooks.ingest.uuid


def main() -> int:
    if not os.environ.get("PYFSR_INSTANCE"):
        print("set PYFSR_INSTANCE to the box alias", file=sys.stderr)
        return 2
    mailbox = os.environ.get("LIVE_MAILBOX", "")
    if not mailbox:
        print("set LIVE_MAILBOX to the test mailbox (kept out of the output)", file=sys.stderr)
        return 2
    from pyfsr import FortiSOAR

    client = FortiSOAR.from_env()
    harness = Harness(client, mailbox=mailbox, folder=os.environ.get("LIVE_FOLDER") or "Inbox")
    return harness.run()


if __name__ == "__main__":
    raise SystemExit(main())
