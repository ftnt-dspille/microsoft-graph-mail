#!/usr/bin/env python3
"""Generate playbooks/ingestion.yaml: the Data Ingestion Wizard collection for Microsoft Graph Mail.

Built from fsr_playbooks.ingestion_template (the framework's three-playbook chain: Init Macros,
Fetch, Ingest). The template's Fetch step is a Utilities REST stand-in; this script swaps that one
step for the connector's own ``search_emails`` operation and keeps the step name, so the template's
wiring (watermark, lagged window, cap, Save Result, Create Record upsert) stays as shipped.

The use case: a reported-phishing mailbox folder becomes FortiSOAR alerts, one per message.

* Fetch reads the mailbox and folder the analyst enters in the wizard (Start configuration fields
  ``mailbox`` and ``folder``; nothing is hard-coded), messages received since the watermark, up to
  Maximum Records Per Run.
* Create Record upserts an alert per message, keyed on ``sourceId``: the message's
  internetMessageId, or the Graph message id when internetMessageId is empty (see SOURCE_ID_EXPR).
* name is the subject; severity is Medium (a mail message has no vendor severity); state and status
  are create-only; the description carries sender, received time, isRead, attachment names and count,
  and a body preview, all escaped.

Regenerate with the framework's interpreter (it owns the template and the ``yaml`` dumper):

    PYTHONPATH=<framework fsr_playbooks checkout>:<pyfsr src> \\
        ~/PycharmProjects/fsr-playbook-framework/.venv/bin/python playbooks/ingestion_spec.py

Then run ``python3 playbooks/build.py`` to compile both YAML sources into playbooks.json.
"""
from __future__ import annotations

import json
import pathlib
import sys

import yaml
from fsr_playbooks.ingestion_template import IngestionSpec, _Dumper, _Literal, ingestion_template

HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parent
OUT = HERE / "ingestion.yaml"
INFO = ROOT / "info.json"

CONNECTOR = "microsoft-graph-mail-v2"
LABEL = "Microsoft Graph Mail v2"
FETCH_NAME = f"> {LABEL} > Fetch"

# Natural key of the alerts module. sourceId is the message's RFC 822 Message-ID; the Graph id is
# the fallback for a message that has none (rare, but Graph does return it empty for some items).
SOURCE_ID_EXPR = (
    "{{ vars.item.internetMessageId | default('', true) | string | trim "
    "or vars.item.id | string }}"
)

# Synthetic record: the Data Mapping preview and the offline mock both read it. Reserved domain
# (.invalid) and invented names only; no real mailbox or person.
SAMPLE_MESSAGE = {
    "id": "AAMkSAMPLE-0001",
    "internetMessageId": "<sample-0001@sample.invalid>",
    "subject": "Sample reported message (preview)",
    "bodyPreview": "Representative message for the Data Mapping preview.",
    "from": {"emailAddress": {"name": "Sample Reporter", "address": "reporter@sample.invalid"}},
    "sender": {"emailAddress": {"name": "Sample Reporter", "address": "reporter@sample.invalid"}},
    "receivedDateTime": "2026-01-01T00:00:00Z",
    "isRead": False,
    "isDraft": False,
    "hasAttachments": True,
    "importance": "normal",
    "attachments": [{
        "id": "AAMkSAMPLE-ATT-0001",
        "name": "sample-invoice.pdf",
        "contentType": "application/pdf",
        "size": 1024,
        "isInline": False,
        "@odata.type": "#microsoft.graph.fileAttachment",
    }],
}

# Description: every value from the message goes through | e. isRead is always written ("isRead:
# true" or "isRead: false") so a later pull that refreshes the message changes the text in place.
DESCRIPTION_TEMPLATE = (
    "{% set frm = (vars.item['from'] or {}).emailAddress or {} %}"
    "{% set atts = vars.item.attachments or [] %}"
    "Reported message from {{ frm.address | default('unknown sender', true) | e }}. "
    "Received {{ vars.item.receivedDateTime | default('unknown time', true) | e }}. "
    "isRead: {{ vars.item.isRead | default(false, true) | lower }}. "
    "Attachments ({{ atts | length }}): "
    "{% for a in atts %}{{ a.name | default('untitled', true) | e }}"
    "{% if not loop.last %}, {% endif %}{% else %}none{% endfor %}. "
    "Preview: {{ vars.item.bodyPreview | default('', true) | truncate(300) | e }}"
)

NAME_TEMPLATE = "{{ vars.item.subject | default('Untitled message', true) | truncate(250) }}"

FETCH_DESCRIPTION = (
    "Reads the last-pull-time watermark and fetches the messages received since then from the "
    "mailbox and folder the wizard's configuration names (Search Emails). The Fetch step is the "
    "connector's search_emails operation; the rest of the chain is the framework's ingestion pattern."
)

FETCH_COMMENT = (
    "Search Emails on the configured mailbox (vars.mailbox) and folder (vars.folder, Inbox by default), "
    "receivedDateTime at or after the watermark, up to Maximum Records Per Run. mark_read and "
    "parse_inline are off, so the message stays unread and no inline images are parsed. The "
    "connector returns the messages as a plain list (Graph's value array, unwrapped). Create Record "
    "upserts on sourceId; status and state are create-only, so triage in FortiSOAR is never reset. "
    "KNOWN GAPS: receivedDateTime does not change when a message is read, so a read-state change is "
    "refreshed only while the message is still inside the window; and search_emails downloads the "
    "bytes of file attachments into the connector's temp folder even with parse_inline off (see "
    "release_notes.md)."
)

WINDOW_COMMENT = (
    "window_from: the watermark when one exists, else now minus the backfill. A separate step so it "
    "can read last_pull_time set by Set Time Configuration."
)


def build_spec(version: str) -> IngestionSpec:
    return IngestionSpec(
        slug=CONNECTOR,
        label=LABEL,
        # Stand-in URL: replaced by the connector step below. Kept so the template validates.
        url="https://unused.invalid/",
        module="alerts",
        source_id_field="id",
        records_path="",
        name_template=NAME_TEMPLATE,
        description_template=DESCRIPTION_TEMPLATE,
        severity_field=None,
        default_severity="Medium",
        sample_record=SAMPLE_MESSAGE,
        backfill_days=7,
        max_items=500,
        lag_seconds=60,
        version=version,
        collection=f"Sample - {LABEL} Ingestion - {version}",
    )


def _fetch_playbook(doc: dict) -> dict:
    return next(p for p in doc["playbooks"] if p["name"] == FETCH_NAME)


def _split_window(steps: list) -> None:
    """Move window_from into its own step. A set_variable step cannot read a var it sets itself
    (the Defender collection found every pull fell back to the backfill), so the window reads
    last_pull_time from the step before."""
    tc = next(i for i, st in enumerate(steps) if st["name"] == "Set Time Configuration")
    tc_step = steps[tc]
    window_expr = tc_step["vars"].pop("window_from")
    tc_step["next"] = "Set Window"
    steps.insert(tc + 1, {
        "name": "Set Window",
        "type": "set_variable",
        "comment": WINDOW_COMMENT,
        "vars": {"window_from": window_expr},
        "next": "Fetch",
    })


def _add_mailbox_fields(fetch_pb: dict) -> None:
    """Start carries Mailbox (UPN) and Folder; Configuration holds their matching vars."""
    start = next(st for st in fetch_pb["steps"] if st["name"] == "Start")
    start["configuration_schema"].extend([
        {"title": "Mailbox (UPN)", "required": True, "editable": True, "visible": True,
         "type": "text", "name": "mailbox", "value": "",
         "tooltip": "The mailbox to read, as its user principal name (its sign-in address). Required."},
        {"title": "Folder", "required": False, "editable": True, "visible": True,
         "type": "text", "name": "folder", "value": "Inbox",
         "tooltip": "Folder to read: Inbox by default, or a nested folder as Parent/Child (for example "
                    "Inbox/Phishing). Empty reads the Inbox."},
    ])
    conf = next(st for st in fetch_pb["steps"] if st["name"] == "Configuration")
    conf["vars"]["mailbox"] = ""
    conf["vars"]["folder"] = "Inbox"


def connector_fetch(doc: dict, sample: dict) -> dict:
    """Replace the template's REST stand-in in the Fetch playbook with search_emails."""
    fetch_pb = _fetch_playbook(doc)
    fetch_pb["description"] = FETCH_DESCRIPTION
    steps = fetch_pb["steps"]
    _split_window(steps)
    _add_mailbox_fields(fetch_pb)
    idx = next(i for i, s in enumerate(steps) if s["name"] == "Fetch")
    # search_emails returns the message list itself, so the mock is the list under "data".
    steps[idx] = {
        "name": "Fetch",
        "type": "connector",
        "connector": CONNECTOR,
        "operation": "search_emails",
        "config": "",
        "comment": FETCH_COMMENT,
        "params": {
            "user_id": "{{ vars.mailbox }}",
            "source": "Folder Path",
            "folder_id": "{{ vars.folder | default('Inbox', true) }}",
            "odata_query": "$filter=receivedDateTime ge {{ vars.window_from }}",
            "limit": "{{ vars.max_items }}",
            "mark_read": False,
            "parse_inline": False,
        },
        "mock_result": _Literal(json.dumps({"data": [sample]}, indent=2) + "\n"),
        "next": "Within Cap",
    }
    return doc


def connector_ingest(doc: dict) -> dict:
    """sourceId: the internetMessageId, falling back to the Graph id (the template keys on
    vars.item.<source_id_field>, which cannot express the fallback)."""
    ingest_pb = next(p for p in doc["playbooks"] if p["name"] == f"{LABEL} > Ingest")
    create = next(st for st in ingest_pb["steps"] if st["name"] == "Create Record")
    create["fields"]["sourceId"] = SOURCE_ID_EXPR
    return doc


def render() -> str:
    """The ingestion collection as YAML text (what ingestion.yaml holds)."""
    version = json.loads(INFO.read_text())["version"]
    doc = ingestion_template(build_spec(version))
    doc = connector_fetch(doc, SAMPLE_MESSAGE)
    doc = connector_ingest(doc)
    header = (
        f"# Data ingestion playbooks for {LABEL} ({CONNECTOR}).\n"
        "# Generated by playbooks/ingestion_spec.py from fsr_playbooks.ingestion_template.\n"
        "# Fetch is the connector's search_emails operation; Create Record upserts alerts on sourceId.\n\n"
    )
    return header + yaml.dump(doc, Dumper=_Dumper, sort_keys=False, allow_unicode=True, width=100)


def main() -> int:
    OUT.write_text(render(), encoding="utf-8")
    print(f"wrote {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
