"""Offline checks for the Data Ingestion Wizard collection (playbooks/ingestion.yaml, compiled into
playbooks/playbooks.json). No box and no tenant: the Jinja is rendered with jinja2 and the stand-ins
FortiSOAR provides (picklist, toJSON, arrow) are small fakes."""
import ast
import json
import re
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


def test_three_playbooks_in_chain_order(doc):
    assert [p["name"] for p in doc["playbooks"]] == [INIT, FETCH, INGEST]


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


def test_window_filter_is_flagged_not_yet_live_verified(doc):
    # The lastModifiedDateTime window is unproven until the live run's C3 check passes; the Fetch
    # comment says so, and so does the spec comment (ingestion_spec.py).
    step = _step(_pb(doc, FETCH), "Fetch")
    assert "NOT YET LIVE-VERIFIED" in step["comment"]
    assert "C3" in step["comment"]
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
    set_window = _step(_pb(doc, FETCH), "Set Window")["vars"]["window_from"]
    macro = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": [{"value": "2026-11-20T00:00:00Z"}]}}},
             "request": {}}
    warm = _render(set_window, vars={**macro, "backfill_days": "7"})
    assert warm == "2026-11-20T00:00:00Z"
    cold = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": []}}}, "request": {}}
    assert _render(set_window, vars={**cold, "backfill_days": "7"}) == "BACKFILL"
    zero = {"steps": {"Get_Macro_Value": {"data": {"hydra:member": [{"value": "0"}]}}}, "request": {}}
    assert _render(set_window, vars={**zero, "backfill_days": "7"}) == "BACKFILL"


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


def test_watermark_moves_only_after_create_record(doc):
    ingest = _pb(doc, INGEST)
    assert _step(ingest, "Create Record")["next"] == "Update Last Pull Time"
    assert _step(ingest, "Update Last Pull Time")["operation"] == "updatemacro"
    assert "Update Last Pull Time" not in _reachable(ingest, skip="Create Record")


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
