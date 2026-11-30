"""Offline suite: every operation runs through the connector's own requests path
against the stateful loopback Graph fake (real HTTP), and the outputs validate
against typed/models.py. Also covers the defects fixed in 1.5.0 and the
captured live fixtures."""
import base64
import ipaddress
import json
import re
import time
from pathlib import Path

import pytest
from pydantic import ValidationError

from conftest import call, saved_configs
from fake_graph import NESTED_ID, USER, WELL_KNOWN, STATE
from typed import OPERATION_MODELS, validate

REPO = Path(__file__).resolve().parent.parent
FIXTURES = REPO / "fixtures" / "live"


# -- coverage ------------------------------------------------------------------

def test_every_operation_is_typed_and_implemented(ops):
    assert len(OPERATION_MODELS) == 26
    assert set(OPERATION_MODELS) == set(ops.operations)


def test_info_json_lists_the_same_operations(ops):
    info = json.loads((REPO / "info.json").read_text())
    assert {o["operation"] for o in info["operations"]} == set(ops.operations)


def test_info_version_has_release_notes_section():
    info = json.loads((REPO / "info.json").read_text())
    notes = (REPO / "release_notes.md").read_text()
    assert ("version " + info["version"]) in notes or ("v" + info["version"]) in notes or info["version"] in notes


def test_no_en_or_em_dashes_in_tracked_sources():
    for path in list(REPO.glob("*.py")) + list((REPO / "typed").glob("*.py")) + [REPO / "info.json"]:
        text = path.read_text(encoding="utf-8")
        assert chr(0x2013) not in text and chr(0x2014) not in text, path.name


# -- reads ---------------------------------------------------------------------

def test_get_folders_lists_root_children(fake, config, ops):
    data = call(ops, config, "get_folders", {"user_id": USER, "limit": 20})
    validate("get_folders", data)
    assert {f["displayName"] for f in data} >= {"Inbox", "Archive", "Deleted Items"}


def test_get_unread_default_folder_is_inbox(fake, config, ops):
    data = call(ops, config, "get_unread_emails", {"user_id": USER, "source": "Folder Path", "folder_id": "Inbox",
                                                   "mark_as_read": False, "parse_inline": False,
                                                   "save_email": False, "limit": 10})
    validate("get_unread_emails", data)
    assert {m["id"] for m in data} == {"m-1"}  # m-3 sits in a subfolder: Inbox-only read excludes it


def test_get_unread_with_no_folder_uses_inbox_not_a_glued_url(fake, config, ops):
    data = call(ops, config, "get_unread_emails", {"user_id": USER, "source": "Folder Path",
                                                   "mark_as_read": False, "parse_inline": False, "save_email": False})
    assert {m["id"] for m in data} == {"m-1"}
    assert all("Inbox" not in c["path"] for c in STATE.calls if "messages" in c["path"])


def test_search_by_subject(fake, config, ops):
    data = call(ops, config, "search_emails", {"user_id": USER, "source": "Folder Path", "folder_id": "Inbox",
                                               "search": "Project Falcon", "limit": 10,
                                               "mark_read": False, "parse_inline": False})
    validate("search_emails", data)
    assert [m["id"] for m in data] == ["m-1"]


def test_folder_id_mode_reads_a_nested_folder_by_id(fake, config, ops):
    data = call(ops, config, "search_emails", {"user_id": USER, "source": "Folder ID", "folder_id": NESTED_ID,
                                               "limit": 10, "mark_read": False, "parse_inline": False})
    assert [m["id"] for m in data] == ["m-3"]


def test_folder_path_mode_reads_a_nested_folder_by_path(fake, config, ops):
    data = call(ops, config, "search_emails", {"user_id": USER, "source": "Folder Path",
                                               "folder_id": "Inbox/Projects", "limit": 10,
                                               "mark_read": False, "parse_inline": False})
    assert [m["id"] for m in data] == ["m-3"]


def test_get_child_folders_by_id_and_by_path(fake, config, ops):
    by_id = call(ops, config, "get_child_folders", {"user_id": USER, "source_folder": "Folder ID",
                                                    "folder_id": WELL_KNOWN["inbox"], "limit": 10})
    validate("get_child_folders", by_id)
    assert [f["id"] for f in by_id] == [NESTED_ID]
    by_path = call(ops, config, "get_child_folders", {"user_id": USER, "source_folder": "Folder Path",
                                                      "folder_id": "Inbox", "limit": 10})
    assert [f["id"] for f in by_path] == [NESTED_ID]


def test_get_child_folders_without_folder_lists_root(fake, config, ops):
    data = call(ops, config, "get_child_folders", {"user_id": USER, "source_folder": "Folder Path", "limit": 10})
    assert {f["displayName"] for f in data} >= {"Inbox", "Archive"}


def test_get_email_categories_returns_both_address_keys(fake, config, ops):
    data = call(ops, config, "get_email_categories", {"user_id": USER, "message_id": "m-1"})
    validate("get_email_categories", data)
    assert data["email_address"] == USER and data["emai_address"] == USER


def _platform_templates(monkeypatch, ops):
    """Templates live on the FortiSOAR platform (/api/3/email_templates), not in Graph."""
    def fake_make_request(path, method, body=None, **kwargs):
        if path == "/api/3/email_templates":
            return {"hydra:member": [{"name": "System: Send email to new user", "subject": "Welcome",
                                      "content": "<p>Hi {{ x }}</p>"}]}
        if path == "/api/query/email_templates":
            return {"hydra:member": [{"subject": "Welcome", "content": "<p>Hi</p>"}]}
        raise AssertionError(path)
    monkeypatch.setattr(ops, "make_request", fake_make_request)
    monkeypatch.setattr(ops, "expand", lambda env, value: value)


def test_get_email_templates_lists_the_platform_templates(fake, config, ops, monkeypatch):
    _platform_templates(monkeypatch, ops)
    data = call(ops, config, "get_email_templates", {})
    validate("get_email_templates", data)
    assert data == ["System: Send email to new user"]


def test_get_email_templates_surfaces_a_platform_failure(fake, config, ops, monkeypatch):
    """No Graph call here, so the error path is the FortiSOAR API: a failure must raise, not return an empty list."""
    def failing_make_request(path, method, body=None, **kwargs):
        raise RuntimeError("platform 503 on " + path)
    monkeypatch.setattr(ops, "make_request", failing_make_request)
    monkeypatch.setattr(ops, "expand", lambda env, value: value)
    with pytest.raises(RuntimeError, match="platform 503"):
        call(ops, config, "get_email_templates", {})


def test_send_email_from_a_template_uses_the_template_subject(fake, config, ops, monkeypatch):
    _platform_templates(monkeypatch, ops)
    data = call(ops, config, "send_email", {"from": "admin@contoso.example.test", "body_type": "Email Template",
                                            "email_templates": "System: Send email to new user",
                                            "to_recipients": USER})
    validate("send_email", data)
    assert STATE.sent[-1]["subject"] == "Welcome"


# -- writes change state --------------------------------------------------------

@pytest.mark.parametrize(
    "alias, display",
    [("junkemail", "Junk Email"), ("deleteditems", "Deleted Items"), ("sentitems", "Sent Items"),
     ("drafts", "Drafts"), ("inbox", "Inbox"), ("archive", "Archive")],
)
def test_wellknown_name_and_display_name_resolve_to_the_same_folder(fake, config, ops, alias, display):
    ms = ops.MicrosoftGraphMail(config)
    by_alias = ms.build_endpoint_by_path(USER, alias)
    assert by_alias == ms.build_endpoint_by_path(USER, display)
    assert by_alias.endswith(WELL_KNOWN[alias])
    assert ms.get_folder_id_by_path(USER, alias) == WELL_KNOWN[alias]


@pytest.mark.parametrize("alias", ["junkemail", "sentitems", "deleteditems", "JunkEmail"])
def test_move_to_a_wellknown_alias(fake, config, ops, alias):
    # Graph's own names are case-insensitive in the URL; the connector matches them the same way.
    expected = WELL_KNOWN[alias.lower()]
    data = call(ops, config, "move_email", {"user_id": USER, "destination_folder": "Folder Path",
                                            "folder_id": alias, "message_id": "m-2"})
    validate("move_email", data)
    assert STATE.messages["m-2"]["parentFolderId"] == expected


def test_an_unknown_wellknown_like_name_is_still_refused(fake, config, ops):
    ms = ops.MicrosoftGraphMail(config)
    with pytest.raises(Exception, match="No such folder"):
        ms.get_folder_id_by_path(USER, "junkmail")


def test_move_changes_the_inbox(fake, config, ops):
    data = call(ops, config, "move_email", {"user_id": USER, "destination_folder": "Folder Path",
                                            "folder_id": "Archive", "message_id": "m-1"})
    validate("move_email", data)
    assert STATE.messages["m-1"]["parentFolderId"] == WELL_KNOWN["archive"]


def test_copy_leaves_the_original_and_adds_a_copy(fake, config, ops):
    before = len(STATE.messages)
    data = call(ops, config, "copy_email", {"user_id": USER, "destination_folder": "Folder Path",
                                            "folder_id": "Archive", "message_id": "m-2"})
    validate("copy_email", data)
    assert "m-2" in STATE.messages and len(STATE.messages) == before + 1


def test_delete_removes_the_message(fake, config, ops):
    data = call(ops, config, "delete_email", {"user_id": USER, "source": "Folder Path", "folder_id": "Inbox",
                                              "message_id": "m-2"})
    validate("delete_email", data)
    assert "m-2" not in STATE.messages


def test_add_then_remove_category_roundtrip(fake, config, ops):
    add = call(ops, config, "add_email_category", {"user_id": USER, "message_id": "m-1",
                                                   "category": "FS-Phish"})
    validate("add_email_category", add)
    assert "FS-Phish" in add["categories"]
    rem = call(ops, config, "remove_email_category", {"user_id": USER, "message_id": "m-1",
                                                      "category": "FS-Phish"})
    validate("remove_email_category", rem)
    assert "FS-Phish" not in rem["categories"]


def test_send_email_lands_in_the_lab_inbox(fake, config, ops):
    data = call(ops, config, "send_email", {"from": "admin@contoso.example.test", "body_type": "Rich Text",
                                            "subject": "Hello", "body": "<p>Hi</p>",
                                            "to_recipients": USER, "importance": "High", "flag": "Flagged"})
    validate("send_email", data)
    assert any(m["subject"] == "Hello" for m in STATE.messages.values())


def test_send_email_without_subject_or_body_does_not_crash(fake, config, ops):
    data = call(ops, config, "send_email", {"from": "admin@contoso.example.test", "body_type": "Rich Text",
                                            "to_recipients": USER})
    validate("send_email", data)
    sent = STATE.sent[-1]
    assert sent["subject"] == "" and sent["body"]["content"] == ""


def test_forward_and_reply_acknowledge(fake, config, ops):
    fwd = call(ops, config, "forward_email", {"from_recipients": USER, "to_recipients": "cara@contoso.example.test",
                                              "message_id": "m-1", "body": "FYI"})
    validate("forward_email", fwd)
    rep = call(ops, config, "send_email_as_reply", {"from_recipients": USER, "message_id": "m-1",
                                                    "to": "admin@contoso.example.test", "body": "Thanks"})
    validate("send_email_as_reply", rep)


# -- error handling and request shape --------------------------------------------

def test_missing_message_raises_connector_error_with_graph_code(fake, config, ops):
    with pytest.raises(Exception) as exc:
        call(ops, config, "get_email_categories", {"user_id": USER, "message_id": "nope"})
    assert "ErrorItemNotFound" in str(exc.value)


def test_bad_token_raises_with_graph_error_object(fake, config, ops, monkeypatch):
    # A 401 makes the connector refresh once; the refreshed token is wrong too, so the
    # second attempt still surfaces Graph's error object.
    _mint(monkeypatch, fake, "still-wrong", accept=False)
    bad = dict(config, access_token="wrong")
    with pytest.raises(Exception) as exc:
        call(ops, bad, "get_folders", {"user_id": USER})
    assert "InvalidAuthenticationToken" in str(exc.value)


def test_non_json_error_body_raises_instead_of_returning_none(fake, config, ops, monkeypatch):
    _mint(monkeypatch, fake, "after-401")
    with pytest.raises(Exception) as exc:
        call(ops, config, "create_email_threat_submission", {
            "input": "Email Content Threat Submission", "@odata.type": "#x", "category": "Not Junk",
            "recipientEmailAddress": USER, "fileContent": "x"})
    assert "401" in str(exc.value) or "Unauthorized" in str(exc.value)


def test_passthrough_get_sends_no_body(fake, config, ops):
    STATE.rules_denied = True  # the mailbox-rule permission is withheld for this check
    with pytest.raises(Exception) as exc:
        call(ops, config, "execute_api_request", {"endpoint": f"/v1.0/users/{USER}/mailFolders/inbox/messageRules",
                                                  "method": "GET"})
    assert "ErrorAccessDenied" in str(exc.value)
    last = [c for c in STATE.calls if c["path"].endswith("/messageRules")][-1]
    assert last["has_body"] is False


def test_passthrough_get_returns_value_envelope_when_allowed(fake, config, ops):
    data = call(ops, config, "execute_api_request", {"endpoint": f"/v1.0/users/{USER}/mailFolders",
                                                     "method": "GET"})
    validate("execute_api_request", data)


# -- token refresh on a rejected or scope-lacking token --------------------------

def _mint(monkeypatch, fake, suffix, accept=True):
    """Stub MSAL so a refresh mints ``<token>-<suffix>`` without a network call."""
    import importlib

    new_token = "{0}-{1}".format(fake.token, suffix)
    if accept:
        fake.state.tokens.append(new_token)
    calls = {"count": 0}

    def fake_generate(self, refresh_token_flag):
        calls["count"] += 1
        return {"access_token": new_token, "expires_in": time.time() + 3600, "refresh_token": None}

    ops_module = importlib.import_module("graph_mail.operations")
    monkeypatch.setattr(ops_module.MicrosoftAuth, "generate_token", fake_generate)
    return new_token, calls


def test_401_refreshes_the_token_once_and_retries(fake, config, ops, monkeypatch):
    new_token, minted = _mint(monkeypatch, fake, "after-401")
    fake.state.force = (401, {"error": {"code": "InvalidAuthenticationToken", "message": "Access token is invalid."}})
    ms = ops.MicrosoftGraphMail(dict(config))
    data = ms.make_rest_call("/v1.0/users", method="GET")
    assert data["value"]
    assert minted["count"] == 1
    assert ms.token == "Bearer " + new_token
    assert saved_configs, "the refreshed token is persisted on the configuration"


def test_403_missing_permission_refreshes_the_token_once_and_retries(fake, config, ops, monkeypatch):
    # Exchange-style denial: the permission text sits in innererror.internalexception
    # ("Access to this API requires the following permissions: 'MailboxSettings.Read,...'").
    new_token, minted = _mint(monkeypatch, fake, "after-403")
    fake.state.force = (403, {"error": {"code": "ErrorAccessDenied", "message": "Access is denied. Check credentials and try again.",
                                        "innererror": {"internalexception": {
                                            "message": "Access to this API requires the following permissions: "
                                                       "'MailboxSettings.Read,MailboxSettings.ReadWrite'."}}}})
    ms = ops.MicrosoftGraphMail(dict(config))
    data = ms.make_rest_call("/v1.0/users", method="GET")
    assert data["value"]
    assert minted["count"] == 1
    assert ms.token == "Bearer " + new_token


def test_403_without_the_permission_marker_is_not_retried(fake, config, ops, monkeypatch):
    # A plain ErrorAccessDenied is a real authorization denial, not a stale token.
    _, minted = _mint(monkeypatch, fake, "unused", accept=False)
    fake.state.force = (403, {"error": {"code": "ErrorAccessDenied", "message": "Access is denied. Check credentials and try again."}})
    ms = ops.MicrosoftGraphMail(dict(config))
    with pytest.raises(Exception) as exc:
        ms.make_rest_call("/v1.0/users", method="GET")
    assert "ErrorAccessDenied" in str(exc.value)
    assert minted["count"] == 0


def test_a_second_401_after_the_refresh_raises(fake, config, ops, monkeypatch):
    _, minted = _mint(monkeypatch, fake, "still-wrong", accept=False)
    fake.state.force = (401, {"error": {"code": "InvalidAuthenticationToken", "message": "Access token is invalid."}})
    ms = ops.MicrosoftGraphMail(dict(config))
    with pytest.raises(Exception) as exc:
        ms.make_rest_call("/v1.0/users", method="GET")
    assert "InvalidAuthenticationToken" in str(exc.value)
    assert minted["count"] == 1


def test_a_failing_refresh_surfaces_the_token_error(fake, config, ops, monkeypatch):
    def broken_generate(self, refresh_token_flag):
        raise Exception("Secret expired. Reset the client secret.")

    monkeypatch.setattr(ops.MicrosoftAuth, "generate_token", broken_generate)
    fake.state.force = (401, {"error": {"code": "InvalidAuthenticationToken", "message": "Access token is invalid."}})
    ms = ops.MicrosoftGraphMail(dict(config))
    with pytest.raises(Exception, match="Secret expired"):
        ms.make_rest_call("/v1.0/users", method="GET")


def test_passthrough_get_returns_the_rules_when_allowed(fake, config, ops):
    data = call(ops, config, "execute_api_request", {"endpoint": f"/v1.0/users/{USER}/mailFolders/inbox/messageRules",
                                                     "method": "GET"})
    validate("execute_api_request", data)
    assert len(data["value"]) == 2


# -- captured live fixtures ------------------------------------------------------

def _fixtures():
    return sorted(FIXTURES.glob("*.json"))


def test_every_operation_has_a_live_fixture():
    names = {json.loads(p.read_text())["operation"] for p in _fixtures()}
    assert names == set(OPERATION_MODELS)


def test_successful_live_captures_validate_against_their_models():
    for path in _fixtures():
        rec = json.loads(path.read_text())
        if not rec["ok"]:
            continue
        try:
            validate(rec["operation"], rec["data"])
        except ValidationError as error:
            pytest.fail("{0} capture does not match its model: {1}".format(rec["operation"], str(error)[:500]))


def test_all_live_captures_succeeded_on_1_6_0():
    # Every success capture is ok. Live refusals are kept under fixtures/live/errors.
    refused = [json.loads(p.read_text())["operation"] for p in _fixtures() if not json.loads(p.read_text())["ok"]]
    assert refused == []


def test_fixtures_are_sanitised():
    for path in _fixtures():
        text = path.read_text()
        assert not re.search(r"[A-Za-z0-9._%+-]+@(?!example\.test)[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text), path.name
        assert "onmicrosoft" not in text, path.name


# -- leak patterns: raw fixture text and base64-decoded text -------------------------

B64_TOKEN = re.compile(r"[A-Za-z0-9_+/=-]{20,}")
ANY_GUID = re.compile(r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b")
PLACEHOLDER_GUID = re.compile(r"00000000-0000-0000-0000-0000000000[0-9a-fA-F]{2}")
UPN_DOMAIN = re.compile(r"(?<![\w.%+-])[A-Za-z0-9._%+-]+@((?:[A-Za-z0-9-]+\.)+[A-Za-z]{2,})")
RESERVED_DOMAINS = ("example.com", "example.org", "example.net")
RESERVED_SUFFIXES = (".test", ".example", ".invalid")
IPV4 = re.compile(r"(?<![\w.])\d{1,3}(?:\.\d{1,3}){3}(?![\w.])")
DOC_NETWORKS = tuple(ipaddress.ip_network(n) for n in ("192.0.2.0/24", "198.51.100.0/24", "203.0.113.0/24"))
CAPTURE_DATE = re.compile(
    r"(?<!\d)202[5-7]-\d{2}-\d{2}(?!\d)|(?<!\d)202[5-7](?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?!\d)")


def _outside_doc_networks(raw):
    try:
        ip = ipaddress.ip_address(raw)
    except ValueError:
        return False
    return not any(ip in net for net in DOC_NETWORKS)


def leak_labels(text):
    """Leak classes present in text: onmicrosoft.com, tenant or case GUIDs (all-zero
    placeholders allowed), UPN domains that are not reserved, IPv4 outside the RFC 5737
    documentation blocks, and 2025-2027 capture dates."""
    labels = set()
    if re.search(r"onmicrosoft\.com", text, re.IGNORECASE):
        labels.add("onmicrosoft.com")
    if any(not PLACEHOLDER_GUID.fullmatch(g) for g in ANY_GUID.findall(text)):
        labels.add("GUID")
    for match in UPN_DOMAIN.finditer(text):
        domain = match.group(1).lower()
        if not (domain.startswith("odata.") or domain in RESERVED_DOMAINS or domain.endswith(RESERVED_SUFFIXES)):
            labels.add("UPN domain")
    if any(_outside_doc_networks(raw) for raw in IPV4.findall(text)):
        labels.add("IP address")
    if CAPTURE_DATE.search(text):
        labels.add("capture date")
    return labels


def base64_views(text):
    """UTF-8 text of every base64 token, decoded with the standard and the url-safe alphabet."""
    for token in B64_TOKEN.findall(text):
        core = token.rstrip("=")
        if len(core) % 4 == 1:
            continue
        padded = core + "=" * (-len(core) % 4)
        for decode in (lambda s: base64.b64decode(s, validate=True), base64.urlsafe_b64decode):
            try:
                yield decode(padded).decode("utf-8")
            except ValueError:  # binascii.Error and UnicodeDecodeError are both ValueError
                continue


def test_fixtures_have_no_leak_in_raw_or_base64_decoded_text():
    problems = []
    for path in sorted(FIXTURES.rglob("*.json")):
        text = path.read_text()
        problems += ["%s: %s" % (path.name, label) for label in sorted(leak_labels(text))]
        for view in base64_views(text):
            problems += ["%s: %s inside a base64 blob" % (path.name, label) for label in sorted(leak_labels(view))]
    assert problems == []


def test_leak_check_sees_through_base64():
    plain = b"From: planted@contoso.onmicrosoft.com\nTenant: 5b1f0c2e-8d4a-4f6b-9c1e-2a7d3e4f5a6b\nClient: 203.0.114.7"
    for blob in (base64.b64encode(plain).decode(), base64.urlsafe_b64encode(plain).decode()):
        found = set()
        for view in base64_views(json.dumps({"fileContent": blob})):
            found |= leak_labels(view)
        assert {"onmicrosoft.com", "GUID", "IP address"} <= found
