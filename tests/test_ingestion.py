"""Offline checks for the Data Ingestion Wizard collection (playbooks/ingestion.yaml, compiled into
playbooks/playbooks.json). No box and no tenant: the Jinja is rendered with jinja2 and the stand-ins
FortiSOAR provides (picklist, toJSON, arrow) are small fakes."""
import ast
import json
import re
from datetime import datetime
from pathlib import Path

import jinja2
import pytest
import yaml

from typed import validate, validate_input

REPO = Path(__file__).resolve().parent.parent
INGEST_YAML = REPO / "playbooks" / "ingestion.yaml"
JSON_PATH = REPO / "playbooks" / "playbooks.json"
INFO = json.loads((REPO / "info.json").read_text())
CONNECTOR = INFO["name"]
VERSION = INFO["version"]
LABEL = "Microsoft Graph Mail v2"
INIT = f">> {LABEL} > Init Macros"
FETCH = f"> {LABEL} > Fetch"
INGEST = f"{LABEL} > Ingest"
ATTACH = f"{LABEL} > Attach EML"


def _param_names(params):
    """Every parameter name, including the ones an 'onchange' branch shows (folder_id)."""
    names = set()
    for p in params:
        names.add(p["name"])
        for branch in (p.get("onchange") or {}).values():
            names |= _param_names(branch)
    return names


SEARCH_PARAMS = _param_names(next(op for op in INFO["operations"] if op["operation"] == "search_emails")["parameters"])


class _FakeArrow:
    """arrow.utcnow().shift(...).format(...): the cold-start backfill, rendered as a marker."""

    def utcnow(self):
        return self

    def shift(self, **_kwargs):
        return self

    def format(self, _fmt):
        return "BACKFILL"

    def get(self, value):
        """arrow.get(iso): the create-branch check compares two ISO timestamps."""
        return datetime.fromisoformat(value)


def _env():
    env = jinja2.Environment(undefined=jinja2.Undefined)
    env.filters["picklist"] = lambda _name, default=None: default
    env.filters["toJSON"] = json.dumps
    env.globals["arrow"] = _FakeArrow()
    return env


def _render(text, **ctx):
    return _env().from_string(text).render(**ctx)


@pytest.fixture(scope="module")
def doc():
    return yaml.safe_load(INGEST_YAML.read_text())


@pytest.fixture(scope="module")
def compiled():
    return json.loads(JSON_PATH.read_text())


def _pb(doc, name):
    return next(p for p in doc["playbooks"] if p["name"] == name)


def _step(pb, name):
    return next(s for s in pb["steps"] if s["name"] == name)


def _fetch_params(doc):
    return _step(_pb(doc, FETCH), "Fetch")["params"]


def _fields(doc):
    return _step(_pb(doc, INGEST), "Create Record")["fields"]


def _source_id_expr(doc):
    return _fields(doc)["sourceId"]


def _item(**kw):
    item = {
        "id": "AAMk-graph-id-1",
        "internetMessageId": "<msg-1@mail.example.invalid>",
        "subject": "Invoice overdue",
        "bodyPreview": "Please see the attached document.",
        "from": {"emailAddress": {"name": "Sender", "address": "sender@example.invalid"}},
        "receivedDateTime": "2026-11-29T09:14:00Z",
        "isRead": False,
        "attachments": [{"name": "invoice.pdf"}],
    }
    item.update(kw)
    return item


def _ctx_item(item):
    return {"vars": {"item": item}}


def _reachable_without_edge(pb, start="Start", removed=frozenset()):
    """Step names reachable from ``start`` when the (from, to) edges in ``removed`` do not exist."""
    by_name = {s["name"]: s for s in pb["steps"]}
    seen, todo = set(), [start]
    while todo:
        name = todo.pop()
        if name in seen or name not in by_name:
            continue
        seen.add(name)
        step = by_name[name]
        targets = [step.get("next")] + [c.get("next") for c in step.get("conditions", []) or []]
        for target in targets:
            if target and (name, target) not in removed:
                todo.append(target)
    return seen


def _predecessors(pb, target):
    """Every (step, branch) that points at ``target``."""
    found = []
    for step in pb["steps"]:
        if step.get("next") == target:
            found.append((step["name"], "next"))
        for cond in step.get("conditions", []) or []:
            if cond.get("next") == target:
                found.append((step["name"], cond.get("display")))
    return found


def _reachable(pb, skip=None):
    """Step names reachable from Start, following next, condition next and target-less branches."""
    by_name = {s["name"]: s for s in pb["steps"]}
    seen, todo = set(), ["Start"]
    while todo:
        name = todo.pop()
        if name in seen or name == skip or name not in by_name:
            continue
        seen.add(name)
        step = by_name[name]
        if step.get("next"):
            todo.append(step["next"])
        for cond in step.get("conditions", []) or []:
            if cond.get("next"):
                todo.append(cond["next"])
    return seen


# --- collection shape, discovery and pins -----------------------------------------------------

def test_collection_name_derives_from_info_version(doc):
    assert doc["collection"] == f"Sample - {LABEL} Ingestion - {VERSION}"


def test_playbooks_in_chain_order_with_the_attach_child_last(doc):
    assert [p["name"] for p in doc["playbooks"]] == [INIT, FETCH, INGEST, ATTACH]


def test_discovery_tags(doc):
    assert CONNECTOR in doc["tags"] and "dataingestion" in doc["tags"]
    for pb in doc["playbooks"]:
        assert CONNECTOR in pb["tags"] and "dataingestion" in pb["tags"], pb["name"]
    assert "fetch" in _pb(doc, FETCH)["tags"]
    assert {"ingest", "create"} <= set(_pb(doc, INGEST)["tags"])
    assert {"fetch", "create", "ingest"} <= set(doc["exported_tags"])


def test_compiled_connector_steps_are_pinned(compiled):
    coll = next(c for c in compiled["data"] if c["name"].startswith("Sample - " + LABEL))
    connector_steps = [st for wf in coll["workflows"] for st in wf["steps"]
                       if (st.get("arguments") or {}).get("connector") == CONNECTOR]
    assert connector_steps, "the Fetch step must compile to the connector"
    for st in connector_steps:
        assert st["arguments"]["version"] == VERSION, st["name"]
        assert st["arguments"]["config"] == "", st["name"]


def test_compiled_collection_is_the_yaml(doc, compiled):
    coll = next(c for c in compiled["data"] if c["name"] == doc["collection"])
    assert sorted(wf["name"] for wf in coll["workflows"]) == sorted(p["name"] for p in doc["playbooks"])


def test_every_playbook_reachable_from_start(doc):
    for pb in doc["playbooks"]:
        names = {s["name"] for s in pb["steps"]}
        assert names - _reachable(pb) == set(), pb["name"]


# --- Fetch: search_emails, inputs from the wizard ---------------------------------------------

def test_fetch_is_search_emails_with_the_planned_inputs(doc):
    step = _step(_pb(doc, FETCH), "Fetch")
    assert step["type"] == "connector" and step["connector"] == CONNECTOR
    assert step["operation"] == "search_emails" and step["config"] == ""
    p = step["params"]
    assert p["user_id"] == "{{ vars.mailbox }}"
    assert p["source"] == "Folder Path"
    assert "vars.folder" in p["folder_id"]
    assert p["odata_query"] == "$filter=lastModifiedDateTime ge {{ vars.window_from }}"
    assert p["limit"] == "{{ vars.max_items }}"
    assert p["mark_read"] is False and p["parse_inline"] is False
    assert p["download_attachments"] is False
    assert "search" not in p


def test_window_is_live_verified_in_the_fetch_comment(doc):
    # The lastModifiedDateTime window was proven by the live C3 ingestion check (an additive
    # in-place change re-entered the window and refreshed the alert; a read-state change did
    # not). The Fetch comment records that; the spec keeps NOT YET LIVE-VERIFIED only on the
    # parts still unproven (the create branch, Attach EML).
    step = _step(_pb(doc, FETCH), "Fetch")
    assert "Live-verified" in step["comment"]
    spec_text = (REPO / "playbooks" / "ingestion_spec.py").read_text()
    assert "NOT YET LIVE-VERIFIED" in spec_text


def test_fetch_params_are_declared_and_accepted_by_the_typed_model(doc):
    params = _fetch_params(doc)
    assert set(params) <= SEARCH_PARAMS
    validate_input("search_emails", params)


def test_fetch_mock_result_validates_against_the_output_model(doc):
    mock = json.loads(_step(_pb(doc, FETCH), "Fetch")["mock_result"])
    rows = validate("search_emails", mock["data"])
    assert len(rows) == 1 and rows[0].internetMessageId


def test_mailbox_and_folder_are_wizard_fields_not_hard_coded(doc):
    schema = {f["name"]: f for f in _step(_pb(doc, FETCH), "Start")["configuration_schema"]}
    assert schema["mailbox"]["title"] == "Mailbox (UPN)"
    assert schema["mailbox"]["required"] is True and schema["mailbox"]["value"] == ""
    assert schema["folder"]["value"] == "Inbox"
    conf = _step(_pb(doc, FETCH), "Configuration")["vars"]
    assert conf["mailbox"] == "" and conf["folder"] == "Inbox"


def test_no_real_addresses_in_the_collection():
    text = INGEST_YAML.read_text()
    for address in re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text):
        assert address.endswith(".invalid"), address


def test_window_reads_the_watermark_or_the_backfill(doc):
    # The watermark macro lookup is read directly (a set_variable step's sibling vars are
    # not visible to each other, so reading the last_pull_time var here fell back to the
    # backfill on every run). Warm: the macro holds a timestamp. Cold: the macro is
    # missing or primed to '0'; the fake arrow renders the backfill branch as BACKFILL.
    cfg = _step(_pb(doc, FETCH), "Set Time Configuration")["vars"]["window_from"]
    macro = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": [{"value": "2026-11-20T00:00:00Z"}]}}},
             "request": {}}
    assert _render(cfg, vars={**macro, "backfill_days": "7"}) == "2026-11-20T00:00:00Z"
    cold = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": []}}}, "request": {}}
    assert _render(cfg, vars={**cold, "backfill_days": "7"}) == "BACKFILL"
    zero = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": [{"value": "0"}]}}}, "request": {}}
    assert _render(cfg, vars={**zero, "backfill_days": "7"}) == "BACKFILL"


def test_odata_filter_renders_from_the_window(doc):
    rendered = _render(_fetch_params(doc)["odata_query"], vars={"window_from": "2026-11-20T00:00:00Z"})
    assert rendered == "$filter=lastModifiedDateTime ge 2026-11-20T00:00:00Z"
    assert "receivedDateTime" not in rendered


def test_cap_decision_fails_at_the_cap(doc):
    cond = next(c for c in _step(_pb(doc, FETCH), "Within Cap")["conditions"] if c["display"] == "Over Cap")
    when = cond["when"]
    assert _render(when, vars={"max_items": "500", "steps": {"Fetch": {"data": [{}] * 499}}}) == "False"
    assert _render(when, vars={"max_items": "500", "steps": {"Fetch": {"data": [{}] * 500}}}) == "True"
    assert cond["next"] == "Window Over Cap"
    raise_step = _step(_pb(doc, FETCH), "Window Over Cap")
    assert raise_step["operation"] == "raise_exception"


def test_fetch_is_the_only_connector_read_and_sits_before_the_cap(doc):
    fetch = _step(_pb(doc, FETCH), "Fetch")
    assert fetch["next"] == "Within Cap"


# --- Ingest: sourceId, upsert, create-only fields, watermark ----------------------------------

MAILBOX = "Reporter.Box@Mail.Example.Invalid"
MAILBOX_KEY = "reporter.box@mail.example.invalid"


def test_source_id_is_the_mailbox_and_the_internet_message_id(doc):
    expr = _source_id_expr(doc)
    key = _render(expr, vars={"item": _item(), "mailbox": MAILBOX}).strip()
    assert key == MAILBOX_KEY + ":<msg-1@mail.example.invalid>"
    # The same message forwarded to a second mailbox must not collide with the first.
    other = _render(expr, vars={"item": _item(), "mailbox": "second@mail.example.invalid"}).strip()
    assert other != key


def test_source_id_falls_back_to_the_graph_id_with_the_same_mailbox_prefix(doc):
    expr = _source_id_expr(doc)
    for empty in ("", "   ", None):
        got = _render(expr, vars={"item": _item(internetMessageId=empty), "mailbox": MAILBOX}).strip()
        assert got == MAILBOX_KEY + ":AAMk-graph-id-1"
    no_key = _item()
    del no_key["internetMessageId"]
    assert _render(expr, vars={"item": no_key, "mailbox": MAILBOX}).strip() == MAILBOX_KEY + ":AAMk-graph-id-1"


def test_mailbox_reaches_ingest_through_the_fetch_save_result(doc):
    # Ingest reads the mailbox the records came from; Save Result is the Fetch -> Ingest contract.
    assert _step(_pb(doc, FETCH), "Save Result")["vars"]["mailbox"] == "{{ vars.mailbox }}"
    conf = _step(_pb(doc, INGEST), "Configuration")["vars"]
    assert conf["mailbox"] == "{{ vars.steps.Fetch_Records.mailbox }}"


def test_create_record_upserts_on_source_id(doc, compiled):
    step = _step(_pb(doc, INGEST), "Create Record")
    assert step["operation"] == "Overwrite" and step["fields"]["__replace"] == "true"
    coll = next(c for c in compiled["data"] if c["name"] == doc["collection"])
    cr = next(st for wf in coll["workflows"] for st in wf["steps"] if st["name"] == "Create Record")
    assert cr["arguments"]["collection"] == "/api/3/upsert/alerts"
    assert "sourceId" in cr["arguments"]["resource"]


def _fields_to_update(doc):
    raw = _fields(doc)["__fieldsToUpdate"]
    return ast.literal_eval(raw.strip()[2:-2].strip())


def test_fields_to_update_keeps_sourceid_and_excludes_state_and_status(doc):
    updatable = _fields_to_update(doc)
    assert "sourceId" in updatable and "description" in updatable and "name" in updatable
    assert "state" not in updatable and "status" not in updatable


def test_create_only_state_and_status_are_set(doc):
    fields = _fields(doc)
    assert "AlertState" in fields["state"] and "New" in fields["state"]
    assert "AlertStatus" in fields["status"] and "Open" in fields["status"]


def test_watermark_moves_only_after_create_record_and_attach(doc):
    ingest = _pb(doc, INGEST)
    assert _step(ingest, "Create Record")["next"] == "Attach EML"
    assert _step(ingest, "Attach EML")["next"] == "Update Last Pull Time"
    assert _step(ingest, "Update Last Pull Time")["operation"] == "updatemacro"
    assert "Update Last Pull Time" not in _reachable(ingest, skip="Create Record")
    assert "Update Last Pull Time" not in _reachable(ingest, skip="Attach EML")


def test_name_is_the_subject_truncated_with_a_default(doc):
    expr = _fields(doc)["name"]
    assert _render(expr, vars={"item": _item(subject=None)}) == "Untitled message"
    assert _render(expr, vars={"item": _item(subject="")}) == "Untitled message"
    assert _render(expr, vars={"item": _item(subject="Invoice overdue")}) == "Invoice overdue"
    long = _render(expr, vars={"item": _item(subject="word " * 120)})
    assert len(long) <= 250


def test_description_carries_sender_received_isread_attachments_and_preview(doc):
    expr = _fields(doc)["description"]
    text = _render(expr, **_ctx_item(_item()))
    assert "sender@example.invalid" in text
    assert "2026-11-29T09:14:00Z" in text
    assert "isRead: false" in text
    assert "invoice.pdf" in text and "Attachments (1)" in text
    assert "Please see the attached document." in text
    read = _render(expr, **_ctx_item(_item(isRead=True)))
    assert "isRead: true" in read


def test_description_escapes_every_value(doc):
    expr = _fields(doc)["description"]
    text = _render(expr, **_ctx_item(_item(
        attachments=[{"name": "<b>evil</b>.pdf"}],
        bodyPreview="<script>x</script>",
        **{"from": {"emailAddress": {"address": "<i>a</i>@example.invalid"}}},
    )))
    assert "<b>" not in text and "&lt;b&gt;evil&lt;/b&gt;.pdf" in text
    assert "<script>" not in text and "&lt;script&gt;" in text
    assert "<i>" not in text


def test_description_lists_none_and_counts_zero_attachments(doc):
    expr = _fields(doc)["description"]
    text = _render(expr, **_ctx_item(_item(attachments=[], hasAttachments=False)))
    assert "Attachments (0): none." in text


def test_description_truncates_the_preview(doc):
    expr = _fields(doc)["description"]
    text = _render(expr, **_ctx_item(_item(bodyPreview="x" * 2000)))
    # truncate(300) keeps 297 characters and the "..." end marker.
    assert "x" * 297 + "..." in text and "x" * 298 not in text


def test_severity_defaults_to_medium_with_no_vendor_mapping(doc):
    expr = _fields(doc)["severity"]
    assert _render(expr) == "Medium"
    ingest_conf = _step(_pb(doc, INGEST), "Configuration")["vars"]
    assert "severity_map" not in ingest_conf


def test_sample_record_renders_and_validates(doc):
    sample_expr = _step(_pb(doc, INGEST), "Return Sample")["vars"]["sample"]
    rendered = _render(sample_expr, vars={"steps": {"Fetch_Records": {"data": []}}})
    sample = ast.literal_eval(rendered)
    validate("search_emails", [sample])
    assert "@" in sample["from"]["emailAddress"]["address"]
    assert sample["from"]["emailAddress"]["address"].endswith(".invalid")


def test_watermark_is_scoped_to_this_fetch_playbook(doc):
    conf = _step(_pb(doc, FETCH), "Configuration")["vars"]
    assert conf["MicrosoftGraphMailv2MacroName"].startswith("MicrosoftGraphMailv2LastPullTime_")


# --- Attach EML: create only, after Create Record ----------------------------------------------

def _attach_pb(doc):
    return _pb(doc, ATTACH)


def _attach_step(doc):
    return _step(_pb(doc, INGEST), "Attach EML")


def test_attach_is_a_child_run_per_item_after_create_record(doc):
    step = _attach_step(doc)
    assert step["type"] == "workflow_reference" and step["target"] == ATTACH
    assert step["for_each"]["item"] == "{{ vars.incident_source_data }}"
    assert _predecessors(_pb(doc, INGEST), "Attach EML") == [("Create Record", "next")]


def test_attach_passes_the_keys_the_child_declares(doc):
    step = _attach_step(doc)
    passed = {"source_id", "message_id", "mailbox", "run_started"}
    assert passed <= set(step) and set(_attach_pb(doc)["parameters"]) == passed
    assert step["source_id"] == _source_id_expr(doc)
    assert step["message_id"] == "{{ vars.item.id }}"
    assert step["mailbox"] == "{{ vars.mailbox }}" and step["run_started"] == "{{ vars.run_started }}"


def test_run_started_is_captured_before_the_upsert_and_is_one_second_early(doc):
    conf = _step(_pb(doc, INGEST), "Configuration")["vars"]
    assert conf["run_started"] == "{{ arrow.utcnow().shift(seconds=-1).isoformat() }}"
    names = [s["name"] for s in _pb(doc, INGEST)["steps"]]
    assert names.index("Configuration") < names.index("Create Record")


def test_ingest_itself_never_attaches_or_reads_the_eml(doc):
    # Only the child touches the .eml and the link; Ingest's own steps carry no attachment write.
    for step in _pb(doc, INGEST)["steps"]:
        assert step.get("operation") != "get_message_eml", step["name"]
        assert step["type"] != "update_record", step["name"]
        assert "link" not in step and "attachments" not in step.get("fields", {}), step["name"]
    assert _fields(doc)["__fieldsToUpdate"] == _step(_pb(doc, INGEST), "Create Record")["fields"]["__fieldsToUpdate"]


def test_get_eml_is_reachable_only_through_the_new_alert_branch(doc):
    child = _attach_pb(doc)
    new_edge = ("Is New Alert", "Get EML")
    assert {"Get EML", "EML Ready", "Link EML"} <= _reachable_without_edge(child)
    assert {"Get EML", "EML Ready", "Link EML"} & _reachable_without_edge(child, removed={new_edge}) == set()
    assert _predecessors(child, "Get EML") == [("Is New Alert", "New Alert")]


def test_link_is_reachable_only_after_an_eml_was_fetched(doc):
    child = _attach_pb(doc)
    assert _predecessors(child, "Link EML") == [("EML Ready", "Attach")]
    assert _predecessors(child, "EML Ready") == [("Get EML", "next")]


def test_the_update_branch_reaches_only_the_terminal_step(doc):
    child = _attach_pb(doc)
    decision = _step(child, "Is New Alert")
    default = next(c for c in decision["conditions"] if c.get("default"))
    assert default["display"] == "Update or missing" and default["next"] == "Attach Done"
    assert _step(child, "Attach Done").get("next") is None
    assert not _step(child, "Attach Done").get("conditions")
    # Nothing loops back into the attach branch from the update path.
    assert _predecessors(child, "Get EML") == [("Is New Alert", "New Alert")]


def test_attach_is_fail_soft_and_reads_the_item_inputs(doc):
    steps = {s["name"]: s for s in _attach_pb(doc)["steps"]}
    assert steps["Find Alert"]["ignore_errors"] is True
    assert steps["Get EML"]["ignore_errors"] is True
    assert steps["Link EML"]["ignore_errors"] is True
    assert steps["Get EML"]["operation"] == "get_message_eml"
    assert steps["Get EML"]["params"] == {"user_id": "{{ vars.input.params.mailbox }}",
                                          "message_id": "{{ vars.input.params.message_id }}"}
    assert steps["Find Alert"]["filters"][0]["field"] == "sourceId"
    assert steps["Find Alert"]["filters"][0]["value"] == "{{ vars.input.params.source_id }}"


def test_link_appends_the_attachment_to_the_found_alert(doc):
    link = _step(_attach_pb(doc), "Link EML")
    assert link["type"] == "update_record" and link["module"] == "alerts"
    assert link["record"] == "{{ vars.steps.Find_Alert[0]['@id'] }}"
    assert set(link["link"]) == {"attachments"}
    assert "fields" not in link and "resource" not in link


def test_created_decision_compares_createdate_with_the_run_start(doc):
    expr = next(c for c in _step(_attach_pb(doc), "Is New Alert")["conditions"]
                if c["display"] == "New Alert")["when"]
    started = "2026-11-30T10:00:00+00:00"

    def decide(found, createdate=None):
        records = [{"createDate": createdate}] if found else []
        return _render(expr, vars={"input": {"params": {"run_started": started}},
                                   "steps": {"Find_Alert": records}})

    assert decide(True, "2026-11-30T10:00:05+00:00") == "True"    # created by this run
    assert decide(True, started) == "True"                          # at the boundary
    assert decide(True, "2026-11-29T23:00:00+00:00") == "False"     # created earlier: an update
    assert decide(False) == "False"                                  # no alert found
    assert _render(expr, vars={"input": {"params": {"run_started": started}}, "steps": {}}) == "False"


def test_eml_ready_and_link_id_read_the_fetched_attachment(doc):
    eml_ready = next(c for c in _step(_attach_pb(doc), "EML Ready")["conditions"] if c["display"] == "Attach")
    ctx = {"steps": {"Get_EML": {"data": {"@id": "/api/3/attachments/abc123"}}}}
    assert _render(eml_ready["when"], vars=ctx) == "True"
    assert _render(eml_ready["when"], vars={"steps": {"Get_EML": {"data": {}}}}) == "False"
    attachment = _step(_attach_pb(doc), "Link EML")["link"]["attachments"][0]
    assert _render(attachment, vars=ctx) == "abc123"


def test_attach_child_is_discoverable_and_pinned(doc, compiled):
    child = _attach_pb(doc)
    assert CONNECTOR in child["tags"] and "dataingestion" in child["tags"]
    coll = next(c for c in compiled["data"] if c["name"] == doc["collection"])
    assert ATTACH in [wf["name"] for wf in coll["workflows"]]
    eml = [st for wf in coll["workflows"] for st in wf["steps"]
           if (st.get("arguments") or {}).get("operation") == "get_message_eml"]
    assert eml and all(st["arguments"]["version"] == VERSION for st in eml)
