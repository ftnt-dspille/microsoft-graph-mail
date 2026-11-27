"""Offline checks for the 1.6.0 operations (message headers, attachments, inbox rules) and
for the input check that runs before any request. Every call goes over real HTTP to the
loopback Graph fake."""
import hashlib
import importlib

import pytest
from pydantic import ValidationError

from conftest import call
from fake_graph import USER, STATE
from typed import validate, validate_input

MSG_WITH_ATTACHMENTS = "m-4"
FILE_ID = "AAMk-att-file"
ITEM_ID = "AAMk-att-item"
REF_ID = "AAMk-att-ref"
FILE_BYTES = b"Invoice 2026: pay acme 420"


@pytest.fixture
def tmp_tmp(tmp_path, ops, monkeypatch):
    monkeypatch.setattr(ops.settings, "TMP_FILE_ROOT", str(tmp_path), raising=False)
    saved = []
    monkeypatch.setattr(ops, "save_file_in_env", lambda env=None, filename=None: saved.append(filename) or {})
    return tmp_path, saved


def test_get_message_returns_internet_headers_for_triage(fake, config, ops):
    data = call(ops, config, "get_message", {"user_id": USER, "message_id": "m-1"})
    validate("get_message", data)
    names = {h["name"]: h["value"] for h in data["internetMessageHeaders"]}
    assert "spf=pass" in names["Authentication-Results"]
    last = [c for c in STATE.calls if c["path"] == f"/v1.0/users/{USER}/messages/m-1"][-1]
    assert last["query"].get("$select", [""])[0].count("internetMessageHeaders") == 1


def test_get_message_lists_attachment_metadata_only_when_flagged(fake, config, ops):
    with_att = call(ops, config, "get_message", {"user_id": USER, "message_id": MSG_WITH_ATTACHMENTS})
    assert with_att["hasAttachments"] is True
    assert [a["name"] for a in with_att["attachments"]] == ["invoice-2026.txt", "Forwarded note", "shared-plan.docx"]
    assert all("contentBytes" not in a for a in with_att["attachments"])
    plain = call(ops, config, "get_message", {"user_id": USER, "message_id": "m-1"})
    assert plain["attachments"] == []


def test_list_attachments_strips_the_bytes(fake, config, ops):
    data = call(ops, config, "list_attachments", {"user_id": USER, "message_id": MSG_WITH_ATTACHMENTS})
    validate("list_attachments", data)
    assert {a["@odata.type"] for a in data} == {"#microsoft.graph.fileAttachment",
                                                "#microsoft.graph.itemAttachment",
                                                "#microsoft.graph.referenceAttachment"}
    assert all("contentBytes" not in a for a in data)


def test_get_file_attachment_is_saved_with_a_matching_sha256(fake, config, ops, tmp_tmp):
    folder, saved = tmp_tmp
    data = call(ops, config, "get_attachment", {"user_id": USER, "message_id": MSG_WITH_ATTACHMENTS,
                                                "attachment_id": FILE_ID})
    validate("get_attachment", data)
    assert data["attachment_type"] == "file" and data["saved"] is True
    assert data["sha256"] == hashlib.sha256(FILE_BYTES).hexdigest()
    assert data["size"] == len(FILE_BYTES)
    assert (folder / data["cyops_file_path"]).read_bytes() == FILE_BYTES
    assert saved == [data["cyops_file_path"]]


def test_item_attachment_is_saved_as_eml(fake, config, ops, tmp_tmp):
    folder, _ = tmp_tmp
    data = call(ops, config, "get_attachment", {"user_id": USER, "message_id": MSG_WITH_ATTACHMENTS,
                                                "attachment_id": ITEM_ID})
    assert data["attachment_type"] == "item" and data["saved"] is True
    assert data["name"].endswith(".eml")
    assert (folder / data["cyops_file_path"]).read_bytes().startswith(b"Subject: Forwarded note")


def test_reference_attachment_is_not_downloaded(fake, config, ops, tmp_tmp):
    _, saved = tmp_tmp
    data = call(ops, config, "get_attachment", {"user_id": USER, "message_id": MSG_WITH_ATTACHMENTS,
                                                "attachment_id": REF_ID})
    validate("get_attachment", data)
    assert data["attachment_type"] == "reference" and data["saved"] is False
    assert data["sourceUrl"] == "https://files.example.test/shared-plan.docx"
    assert data["cyops_file_path"] is None and saved == []


def test_list_inbox_rules_flags_forwarding_and_deletion(fake, config, ops):
    data = call(ops, config, "list_inbox_rules", {"user_id": USER})
    validate("list_inbox_rules", data)
    by_name = {r["displayName"]: r for r in data}
    assert by_name["Forward invoices"]["forwardsOrRedirects"] is True
    assert by_name["Forward invoices"]["deletesMail"] is False
    assert by_name["Hide alerts"]["deletesMail"] is True
    assert by_name["Hide alerts"]["forwardsOrRedirects"] is False


def test_delete_inbox_rule_removes_only_that_rule(fake, config, ops):
    data = call(ops, config, "delete_inbox_rule", {"user_id": USER, "rule_id": "AQAA-rule-fwd"})
    validate("delete_inbox_rule", data)
    assert data["rule_id"] == "AQAA-rule-fwd"
    assert [r["id"] for r in STATE.rules] == ["AQAA-rule-del"]


def test_delete_unknown_inbox_rule_is_an_error(fake, config, ops):
    from connectors.core.connector import ConnectorError
    with pytest.raises(ConnectorError) as exc:
        call(ops, config, "delete_inbox_rule", {"user_id": USER, "rule_id": "nope"})
    assert "ErrorItemNotFound" in str(exc.value)


def test_input_check_refuses_a_missing_message_id_before_any_request(fake, config):
    from connectors.core.connector import ConnectorError
    conn = importlib.import_module("graph_mail.connector").MSGraphMail()
    conn._info_json = {"name": "microsoft-graph-mail-v2", "version": "1.6.0"}
    before = len(STATE.calls)
    with pytest.raises(ConnectorError) as exc:
        conn.execute(dict(config), "get_message", {"user_id": USER, "message_id": ""})
    assert "message_id" in str(exc.value)
    assert len(STATE.calls) == before


def test_input_check_accepts_loose_optional_values():
    validate_input("get_unread_emails", {"user_id": USER, "limit": "", "source": "Folder Path",
                                         "mark_as_read": False, "save_email": None})
    with pytest.raises(ValidationError):
        validate_input("delete_inbox_rule", {"user_id": USER})


def test_numeric_ids_from_jinja_validate_as_strings():
    # Jinja renders a numeric id as an int; the str id fields must accept it.
    out = validate_input("get_message", {"user_id": 1, "message_id": 2})
    assert out["user_id"] == "1" and out["message_id"] == "2"
    assert validate_input("delete_inbox_rule", {"user_id": 3, "rule_id": 4})["rule_id"] == "4"


def test_execute_api_request_input_needs_an_endpoint():
    with pytest.raises(ValidationError):
        validate_input("execute_api_request", {"method": "GET"})
    validate_input("execute_api_request", {"endpoint": "/v1.0/me", "method": "GET", "query_params": {}})
