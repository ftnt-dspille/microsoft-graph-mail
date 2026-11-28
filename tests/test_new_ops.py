"""Offline checks for the 1.6.0 operations (message headers, attachments, inbox rules) and
for the input check that runs before any request. Every call goes over real HTTP to the
loopback Graph fake."""
import hashlib
import importlib

import pytest
from pydantic import ValidationError

from conftest import call
from fake_graph import USER, SENDER, STATE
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


# --- delete_messages_bulk (ported from microsoft-graph_dev del_message_bulk) ---------------------

def test_bulk_delete_removes_each_listed_message_and_reports_it(fake, config, ops):
    data = call(ops, config, "delete_messages_bulk", {"user_list": [
        {"user_id": USER, "message_id": "m-1"}, {"user_id": USER, "message_id": "m-3"}]})
    validate("delete_messages_bulk", data)
    assert [m["message_id"] for m in data["Message_Deleted_List"]] == ["m-1", "m-3"]
    assert data["Error_List"] == [] and data["Total_Requested"] == 2 and data["Total_Users_Processed"] == 1
    assert "m-1" not in STATE.messages and "m-3" not in STATE.messages
    assert "m-2" in STATE.messages


def test_bulk_delete_accepts_the_list_as_a_json_string(fake, config, ops):
    data = call(ops, config, "delete_messages_bulk", {"user_list": '[{"user_id": "%s", "message_id": "m-2"}]' % USER})
    assert data["Message_Deleted_List"][0]["message_id"] == "m-2"


def test_bulk_delete_reports_a_missing_message_and_still_deletes_the_rest(fake, config, ops):
    data = call(ops, config, "delete_messages_bulk", {"user_list": [
        {"user_id": USER, "message_id": "AAMk-gone"}, {"user_id": USER, "message_id": "m-1"}]})
    validate("delete_messages_bulk", data)
    assert [m["message_id"] for m in data["Message_Deleted_List"]] == ["m-1"]
    assert data["Error_List"][0]["message_id"] == "AAMk-gone"
    assert "ErrorItemNotFound" in data["Error_List"][0]["error_msg"]


def test_bulk_delete_reports_a_throttled_message_without_failing_the_run(fake, config, ops):
    STATE.force = (429, {"error": {"code": "ApplicationThrottled", "message": "Too many requests."}})
    data = call(ops, config, "delete_messages_bulk", {"user_list": [{"user_id": USER, "message_id": "m-1"}]})
    assert data["Message_Deleted_List"] == [] and "ApplicationThrottled" in data["Error_List"][0]["error_msg"]
    assert "m-1" in STATE.messages


def test_bulk_delete_reports_a_forbidden_message(fake, config, ops):
    STATE.force = (403, {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}})
    data = call(ops, config, "delete_messages_bulk", {"user_list": [{"user_id": USER, "message_id": "m-2"}]})
    assert "ErrorAccessDenied" in data["Error_List"][0]["error_msg"] and "m-2" in STATE.messages


def test_bulk_delete_reports_an_unauthorised_token_per_message(fake, config, ops):
    STATE.force = (401, {"error": {"code": "InvalidAuthenticationToken", "message": "Access token is invalid."}})
    data = call(ops, config, "delete_messages_bulk", {"user_list": [{"user_id": USER, "message_id": "m-2"}]})
    assert "InvalidAuthenticationToken" in data["Error_List"][0]["error_msg"]


@pytest.mark.parametrize("bad", ["not json", "[]", "{}", 7])
def test_bulk_delete_refuses_a_malformed_list_before_any_request(fake, config, ops, bad):
    with pytest.raises(ValidationError):
        validate_input("delete_messages_bulk", {"user_list": bad})
    with pytest.raises(Exception):
        call(ops, config, "delete_messages_bulk", {"user_list": bad})
    assert not any(c["method"] == "DELETE" for c in STATE.calls)


def test_bulk_delete_refuses_more_than_200_messages(fake, config, ops):
    too_many = [{"user_id": USER, "message_id": "m-%d" % i} for i in range(201)]
    with pytest.raises(ValidationError):
        validate_input("delete_messages_bulk", {"user_list": too_many})


def test_bulk_delete_refuses_ids_that_could_change_the_url(fake, config):
    with pytest.raises(ValidationError):
        validate_input("delete_messages_bulk", {"user_list": [{"user_id": "a/b", "message_id": "m-1"}]})
    with pytest.raises(ValidationError):
        validate_input("delete_messages_bulk", {"user_list": [{"user_id": USER, "message_id": "m 1"}]})


# --- 3.0.1: dropdown sources, all-folders search, rule picker ------------------------------------

def test_mailbox_dropdown_lists_the_tenant_users_sorted(fake, config, ops):
    names = call(ops, config, "list_mailbox_users", {})
    validate("list_mailbox_users", names)
    assert names == sorted(names, key=str.lower) and USER in names and SENDER in names


def test_folder_dropdown_lists_nested_folders_as_paths(fake, config, ops):
    paths = call(ops, config, "list_mail_folder_paths", {"user_id": USER})
    validate("list_mail_folder_paths", paths)
    assert "Inbox" in paths and "Inbox/Projects" in paths and "Sent Items" in paths


def test_folder_dropdown_is_empty_until_a_mailbox_is_picked(fake, config, ops):
    assert call(ops, config, "list_mail_folder_paths", {"user_id": ""}) == []
    assert call(ops, config, "list_inbox_rule_choices", {}) == []


def test_rule_dropdown_shows_name_and_id(fake, config, ops):
    choices = call(ops, config, "list_inbox_rule_choices", {"user_id": USER})
    validate("list_inbox_rule_choices", choices)
    assert "Hide alerts [AQAA-rule-del]" in choices


def test_delete_inbox_rule_accepts_the_dropdown_value(fake, config, ops):
    data = call(ops, config, "delete_inbox_rule", {"user_id": USER, "rule_id": "Hide alerts [AQAA-rule-del]"})
    assert data["rule_id"] == "AQAA-rule-del"
    assert all(r["id"] != "AQAA-rule-del" for r in STATE.rules)


def test_search_all_folders_reads_the_mailbox_wide_collection(fake, config, ops):
    data = call(ops, config, "search_emails", {"user_id": USER, "source": "All Folders", "limit": 50})
    validate("search_emails", data)
    ids = {m["id"] for m in data}
    assert {"m-1", "m-3"} <= ids
    last = [c for c in STATE.calls if c["path"] == f"/v1.0/users/{USER}/messages"][-1]
    assert "mailFolders" not in last["path"]


def test_search_one_folder_is_unchanged(fake, config, ops):
    data = call(ops, config, "search_emails", {"user_id": USER, "source": "Folder Path", "folder_id": "Inbox", "limit": 50})
    ids = {m["id"] for m in data}
    assert "m-1" in ids and "m-3" not in ids
