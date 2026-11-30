#!/usr/bin/env python3
"""Generate playbooks/ingestion.yaml: the Data Ingestion Wizard collection for Microsoft Graph Mail.

Built from fsr_playbooks.ingestion_template (the framework's three-playbook chain: Init Macros,
Fetch, Ingest). The template's Fetch step is a Utilities REST stand-in; this script swaps that one
step for the connector's own ``search_emails`` operation and keeps the step name, so the template's
wiring (watermark, lagged window, cap, Save Result, Create Record upsert) stays as shipped.

The use case: a reported-phishing mailbox folder becomes FortiSOAR alerts, one per message.

* Fetch reads the mailbox and folder the analyst enters in the wizard (Start configuration fields
  ``mailbox`` and ``folder``; nothing is hard-coded), messages modified since the watermark
  (lastModifiedDateTime; not yet live-verified, see the window comment in connector_fetch), up to
  Maximum Records Per Run.
* Create Record upserts an alert per message, keyed on ``sourceId``: ``<mailbox>:<internetMessageId>``
  (the mailbox lower-cased, so the same message forwarded to two mailboxes gets two alerts), or
  ``<mailbox>:<Graph message id>`` when internetMessageId is empty (see SOURCE_ID_EXPR).
* name is the subject; severity is Medium (a mail message has no vendor severity); state and status
  are create-only; the description carries sender, received time, isRead, attachment names and count,
  and a body preview, all escaped.

Regenerate with the framework's interpreter (it owns the template and the ``yaml`` dumper):

    PYTHONPATH=<framework fsr_playbooks checkout>:<pyfsr src> \\
        ~/PycharmProjects/fsr-playbook-framework/.venv/bin/python playbooks/ingestion_spec.py

Then run ``python3 playbooks/build.py`` to compile both YAML sources into playbooks.json.

Attach EML (create only). The .eml is attached to an alert only when this run CREATED the alert:

* Ingest runs Create Record (the upsert, unchanged), then an Attach EML step: a for_each over the
  window's items that calls the child playbook ``<Label> > Attach EML`` once per message.
* The child finds the alert by sourceId (find_record) and reads its createDate. An alert whose
  createDate is at or after ``run_started`` (captured in Configuration, one second early to absorb
  clock truncation) was created by this run; an older alert was only updated, and the child stops
  there. A missing alert stops there too.
* Only for a new alert does the child call get_message_eml and link the stored .eml to the alert
  with update_record ``link: {attachments: [...]}`` (append, as the FortiEDR v2 evidence step does).
* Both connector steps are fail-soft (ignore_errors): an attach failure leaves the alert without its
  .eml but never stops the upsert or the watermark.

NOT YET LIVE-VERIFIED on a box: the createDate comparison, find_record's list output, and the
attachment link. The live run (make ingestion) must show one .eml on a new alert and none on an
update.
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
INGEST_NAME = f"{LABEL} > Ingest"
ATTACH_NAME = f"{LABEL} > Attach EML"

# Natural key of the alerts module. sourceId is the message's RFC 822 Message-ID; the Graph id is
# the fallback for a message that has none (rare, but Graph does return it empty for some items).
SOURCE_ID_EXPR = (
    "{{ ((vars.mailbox | default('', true) | string | trim | lower) ~ ':' ~ "
    "(vars.item.internetMessageId | default('', true) | string | trim "
    "or vars.item.id | string)) }}"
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
    "lastModifiedDateTime at or after the watermark, up to Maximum Records Per Run. mark_read and "
    "parse_inline are off, so the message stays unread and no inline images are parsed. "
    "download_attachments is off: each message's attachments come back as metadata only, and nothing "
    "is written to the connector's temp folder. The connector returns the messages as a plain list "
    "(Graph's value array, unwrapped). Create Record upserts on sourceId, '<mailbox>:<internetMessageId>' "
    "(the Graph id after the mailbox when internetMessageId is empty); status and state are create-only, "
    "so triage in FortiSOAR is never reset. NOT YET LIVE-VERIFIED: the lastModifiedDateTime window "
    "(a read-state change should move a message into the window and refresh its alert). The live run "
    "(make ingestion, check C3) will prove it. The Attach EML step attaches the .eml to a NEW alert only "
    "(create only, NOT YET LIVE-VERIFIED); see ingestion_spec.py and the README."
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
    # The mailbox travels to Ingest with the records: sourceId is '<mailbox>:<id>' and Ingest has no
    # other way to read the wizard's mailbox (it reads the Fetch playbook's Save Result, as the template
    # does for the macro).
    save = next(st for st in steps if st["name"] == "Save Result")
    save["vars"]["mailbox"] = "{{ vars.mailbox }}"
    # NOT YET LIVE-VERIFIED (3.0.4). receivedDateTime does not change when a message is read or
    # flagged; lastModifiedDateTime does, so the window is meant to pick up read-state changes. The live
    # run's C3 check is the proof; until it passes, treat this filter as unproven.
    odata_window = "$filter=lastModifiedDateTime ge {{ vars.window_from }}"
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
            "odata_query": odata_window,
            "limit": "{{ vars.max_items }}",
            "mark_read": False,
            "parse_inline": False,
            "download_attachments": False,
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
    # The mailbox the records came from, read off the Fetch playbook's Save Result (see connector_fetch).
    conf = next(st for st in ingest_pb["steps"] if st["name"] == "Configuration")
    conf["vars"]["mailbox"] = "{{ vars.steps.Fetch_Records.mailbox }}"
    return doc


# Run start for the attach decision: an alert created at or after this moment came from this run. One
# second early, so a createDate stored to the second cannot land just before it.
RUN_STARTED_EXPR = "{{ arrow.utcnow().shift(seconds=-1).isoformat() }}"

ATTACH_DESCRIPTION = (
    "Child of the ingestion Ingest playbook, run once per message after Create Record. Attaches the "
    "message's .eml to its alert only when this run created the alert (createDate at or after "
    "run_started). An updated alert is left alone."
)

ATTACH_TAGS = ["dataingestion", "attach"]

ATTACH_PARAMETERS = ["source_id", "message_id", "mailbox", "run_started"]

ATTACH_CREATED_EXPR = (
    "{{ (vars.steps.Find_Alert | default([], true) | length) > 0 and "
    "(arrow.get(vars.steps.Find_Alert[0].createDate) >= arrow.get(vars.input.params.run_started)) }}"
)

EML_ID_EXPR = "{{ (vars.steps.Get_EML.data['@id'] | default('', true) | string) | length > 0 }}"


def connector_attach(doc: dict) -> dict:
    """Create-only .eml attach: Ingest gains an Attach EML step after Create Record, and a child
    playbook that does the per-item work (see the module docstring)."""
    ingest_pb = next(p for p in doc["playbooks"] if p["name"] == INGEST_NAME)
    steps = ingest_pb["steps"]
    conf = next(st for st in steps if st["name"] == "Configuration")
    conf["vars"]["run_started"] = RUN_STARTED_EXPR
    create = next(st for st in steps if st["name"] == "Create Record")
    create["next"] = "Attach EML"
    idx = steps.index(create) + 1
    steps.insert(idx, {
        "name": "Attach EML",
        "type": "workflow_reference",
        "comment": (
            "Once per message, after Create Record. The child attaches the .eml only when this run created "
            "the alert (see ATTACH_DESCRIPTION in ingestion_spec.py). Fail-soft inside the child."
        ),
        "target": ATTACH_NAME,
        "for_each": {"item": "{{ vars.incident_source_data }}", "condition": ""},
        "source_id": SOURCE_ID_EXPR,
        "message_id": "{{ vars.item.id }}",
        "mailbox": "{{ vars.mailbox }}",
        "run_started": "{{ vars.run_started }}",
        "apply_async": False,
        "pass_parent_env": False,
        "pass_input_record": False,
        "next": "Update Last Pull Time",
    })
    doc["playbooks"].append(_attach_playbook())
    return doc


def _attach_playbook() -> dict:
    """The child: Find Alert -> Is New Alert -> Get EML -> EML Ready -> Link EML. Only the Is New Alert
    branch reaches Get EML and Link EML; the update branch goes straight to Attach Done."""
    return {
        "name": ATTACH_NAME,
        "description": ATTACH_DESCRIPTION,
        "tags": [CONNECTOR] + ATTACH_TAGS,
        "is_active": True,
        "parameters": ATTACH_PARAMETERS,
        "steps": [
            {"name": "Start", "type": "start", "module": "alerts", "button_label": ATTACH_NAME,
             "requires_record": False, "next": "Find Alert"},
            {"name": "Find Alert", "type": "find_record", "module": "alerts",
             "comment": "The alert this message was upserted to, by sourceId. The list is empty if the "
                        "upsert did not land; that stops the attach and nothing else.",
             "filters": [{"field": "sourceId", "operator": "eq", "value": "{{ vars.input.params.source_id }}"}],
             "limit": 1, "ignore_errors": True, "next": "Is New Alert"},
            {"name": "Is New Alert", "type": "decision",
             "comment": "Created by this run, not updated: createDate at or after run_started. The only "
                        "branch that attaches.",
             "conditions": [
                 {"display": "New Alert", "when": ATTACH_CREATED_EXPR, "next": "Get EML"},
                 {"display": "Update or missing", "default": True, "next": "Attach Done"},
             ]},
            {"name": "Get EML", "type": "connector", "connector": CONNECTOR,
             "operation": "get_message_eml", "config": "", "ignore_errors": True,
             "comment": "The message as an .eml, stored in the FortiSOAR file store (create branch only).",
             "params": {"user_id": "{{ vars.input.params.mailbox }}",
                        "message_id": "{{ vars.input.params.message_id }}"},
             "next": "EML Ready"},
            {"name": "EML Ready", "type": "decision",
             "conditions": [
                 {"display": "Attach", "when": EML_ID_EXPR, "next": "Link EML"},
                 {"display": "No EML", "default": True, "next": "Attach Done"},
             ]},
            {"name": "Link EML", "type": "update_record", "module": "alerts",
             "record": "{{ vars.steps.Find_Alert[0]['@id'] }}", "ignore_errors": True,
             "comment": "`link:` APPENDS the attachment (the FortiEDR v2 evidence pattern); a plain fields "
                        "write would replace the attachments the record already carries.",
             "link": {"attachments": ["{{ vars.steps.Get_EML.data['@id'].split('/') | last }}"]},
             "next": "Attach Done"},
            {"name": "Attach Done", "type": "set_variable",
             "comment": "Terminal step both branches converge on. Reads no step output: Link EML runs on one branch "
                        "only, so a read here would be branch-dependent.",
             "vars": {"attach_state": "finished"}},
        ],
    }


def render() -> str:
    """The ingestion collection as YAML text (what ingestion.yaml holds)."""
    version = json.loads(INFO.read_text())["version"]
    doc = ingestion_template(build_spec(version))
    doc = connector_fetch(doc, SAMPLE_MESSAGE)
    doc = connector_ingest(doc)
    doc = connector_attach(doc)
    header = (
        f"# Data ingestion playbooks for {LABEL} ({CONNECTOR}).\n"
        "# Generated by playbooks/ingestion_spec.py from fsr_playbooks.ingestion_template.\n"
        "# Fetch is the connector's search_emails operation; Create Record upserts alerts on sourceId;\n"
        "# Attach EML attaches the .eml to alerts this run created (child playbook, create only).\n\n"
    )
    return header + yaml.dump(doc, Dumper=_Dumper, sort_keys=False, allow_unicode=True, width=100)


def main() -> int:
    OUT.write_text(render(), encoding="utf-8")
    print(f"wrote {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
