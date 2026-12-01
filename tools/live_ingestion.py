#!/usr/bin/env python3
"""Live proof for the Data Ingestion Wizard collection: messages in a reported-mail folder become alerts.

Runs the wizard's own ingest path on one box (trigger_ingestion, the Trigger Ingestion Now button) and
checks the outcome against the mailbox itself (Search Emails, the connector's own operation) and against
the alerts module:

  C1 first pull       every message in the window becomes one alert, keyed on sourceId, and the
                      last-pull-time watermark advances
  C2 re-pull          nothing new: no new alert records, no duplicate sourceIds, the watermark advances
  C3 in-place update  a category is added to one ingested message; the next pull refreshes its alert
                      in place (same record id, no duplicate), the sourcedata carries the category, and
                      the analyst's own alert status is left alone. Additive changes (category, flag)
                      move lastModifiedDateTime and re-enter the window; read-state changes do NOT
                      (verified on the lab tenant, against the release notes' claim). The category is
                      cleared afterwards; removal does not move the timestamp, so no pull follows.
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

The mailbox must hold at least one message in the folder that the wizard has ingested (seeded before
the first run, for example with tools/seed_mailboxes.py). C3 needs a message whose in-place mutation
re-enters the watermark window: additive changes (category, flag) move lastModifiedDateTime; a
read-state change does not, so C3 uses a category.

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
C3_CATEGORY = "FSR-Live-Test"  # the additive in-place mutation C3 applies and clears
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
        """The macro's value, or None on a cold start (missing, or the primed '0')."""
        try:
            val = self.c.wf_tools.dynamic_variable(self.macro)
        except Exception:  # noqa: BLE001 - a missing variable is the cold-start state
            return None
        return val if val and str(val) != "0" else None

    def window(self, stamp: str | None) -> str:
        """The filter stamp for a watermark: a cold start reads the bounded backfill."""
        return stamp if stamp else _stamp(shift_days=-BACKFILL_DAYS)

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
        window1 = self.window(wm0)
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
        expected2 = {_graph_key(self.mailbox, m) for m in self.messages_since(self.window(wm1))}
        n2 = len(after1)
        r2 = self.trigger_and_wait("re-pull")
        after2 = self.alerts()
        by2 = self.by_source_id(after2)
        dups2 = sum(1 for v in by2.values() if len(v) > 1)
        wm2 = self.watermark()
        self.check("C2 re-pull creates no duplicates and advances the watermark",
                   r2["status"] in OK_RUN and dups2 == 0 and len(after2) - n2 == len(set(by2) - set(by1))
                   and wm1 is not None and wm2 is not None and wm2 > wm1,
                   run=r2["task_id"], run_status=r2["status"], messages_in_window=len(expected2),
                   alerts_before=n2, alerts_after=len(after2), duplicate_source_ids=dups2,
                   watermark_before=wm1, watermark_after=wm2)

        # C3 in-place update, then C4 mapping preview
        self.check_in_place(by2)
        self.check_preview()

        self.evidence["finished"] = _stamp()
        EVIDENCE.parent.mkdir(parents=True, exist_ok=True)
        EVIDENCE.write_text(json.dumps(self.evidence, indent=2, default=str))
        failed = [c["check"] for c in self.evidence["checks"] if not c["ok"]]
        print(f"evidence: {EVIDENCE}")
        return 1 if failed else 0

    def _patch_categories(self, graph_id: str, categories: list[str]) -> None:
        self.graph("execute_api_request", endpoint=f"/v1.0/users/{self.mailbox}/messages/{graph_id}",
                   method="PATCH", payload={"categories": categories})

    def _get_message(self, graph_id: str) -> dict:
        out = self.graph("execute_api_request",
                         endpoint=f"/v1.0/users/{self.mailbox}/messages/{graph_id}", method="GET")
        return json.loads(out) if isinstance(out, str) else (out if isinstance(out, dict) else {})

    def _await_modified(self, graph_id: str, baseline: str) -> str | None:
        """Graph can serve a mailbox search before a PATCH has settled: poll the direct GET until
        lastModifiedDateTime moves past the baseline, bounded."""
        for _ in range(6):
            lm = self._get_message(graph_id).get("lastModifiedDateTime")
            if lm and lm > baseline:
                return lm
            time.sleep(10)
        return self._get_message(graph_id).get("lastModifiedDateTime")

    def check_in_place(self, by_key: dict[str, list[dict]]) -> None:
        # One ingested message; its Graph id is in the alert's sourcedata. Read-state changes do
        # NOT move lastModifiedDateTime (verified on the lab tenant), so the in-place mutation is
        # a category add: an additive change, which moves the timestamp and re-enters the window.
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
            if data.get("id"):
                target = (key, alerts[0], str(data["id"]))
                break
        if target is None:
            self.check("C3 in-place update", False, reason="no single-alert ingested message to update")
            return
        key, alert, graph_id = target
        rec_id = self.rec_id(alert)
        analyst = "Investigating"
        self.c.alerts.update(rec_id, {"status": analyst})
        try:
            baseline = self._get_message(graph_id).get("lastModifiedDateTime") or ""
            self._patch_categories(graph_id, [C3_CATEGORY])
            modified = self._await_modified(graph_id, baseline)
            r3 = self.trigger_and_wait("in-place update")
            cur = self.c.alerts.get(rec_id, resolve_picklists=True)
            same = [a for a in self.alerts() if str(a.get("sourceId")) == key]
            src = cur.get("sourcedata") or {}
            if isinstance(src, str):
                try:
                    src = json.loads(src)
                except ValueError:
                    src = {}
            cats = src.get("categories") or []
            self.check("C3 in-place update keeps the record, the analyst status and carries the category",
                       r3["status"] in OK_RUN and len(same) == 1 and self.rec_id(same[0]) == rec_id
                       and C3_CATEGORY in cats and cur.get("status") == analyst,
                       run=r3["task_id"], run_status=r3["status"], matching_alerts=len(same),
                       record_id_same=bool(same) and self.rec_id(same[0]) == rec_id,
                       analyst_status_after=cur.get("status"), categories_after=cats,
                       modified_before_pull=modified)
        finally:
            # Category REMOVAL does not move lastModifiedDateTime either, so no pull follows
            # the cleanup: the alert keeps the category in its sourcedata until the message
            # changes again. The mailbox is left as it was found.
            self._patch_categories(graph_id, [])
            cleared = self._get_message(graph_id).get("categories") or []
            self.check("C3 cleanup: the test category is cleared from the message",
                       C3_CATEGORY not in cleared, categories_after_cleanup=cleared)

    def check_preview(self) -> None:
        """Data Mapping preview: the ingest playbook fires with request.env_setup (as the wizard does).

        Reads its own before-state: C3's real ingest runs legitimately advance the watermark
        between C2 and C4, so a value captured earlier would blame that move on the preview.
        """
        alerts_before = self.alerts()
        wm_before = self.watermark()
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
    from pyfsr.instances import InstanceRegistry

    client = InstanceRegistry.load().client(os.environ["PYFSR_INSTANCE"])
    client.timeout = int(os.environ.get("FSR_TIMEOUT", "180"))  # the 30s default times out on a busy box
    harness = Harness(client, mailbox=mailbox, folder=os.environ.get("LIVE_FOLDER") or "Inbox")
    return harness.run()


if __name__ == "__main__":
    raise SystemExit(main())
