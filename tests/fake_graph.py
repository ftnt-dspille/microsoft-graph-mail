"""Stateful loopback fake of the Microsoft Graph mail endpoints the connector calls.

Plain HTTP on 127.0.0.1, served by a real ThreadingHTTPServer so the connector's
requests, status mapping and body handling run for real. Response shapes follow
the live captures in fixtures/live/ (see typed/models.py).

Seeded state mirrors the lab mailbox: an Inbox with three messages, a nested
'Projects' folder under the Inbox, an Archive, and Deleted Items. Sending,
forwarding, replying, moving, copying, deleting and categorising change the
state, so a test can check the mailbox after a playbook-shaped sequence.
"""
from __future__ import annotations

import copy
import json
import re
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, unquote, urlparse

USER = "alicia@contoso.example.test"
SENDER = "admin@contoso.example.test"
TOKEN = "fake-access-token"
WELL_KNOWN = {"inbox": "AAMk-inbox", "archive": "AAMk-archive", "deleteditems": "AAMk-deleted",
              "drafts": "AAMk-drafts", "sentitems": "AAMk-sent", "junkemail": "AAMk-junk",
              "msgfolderroot": "AAMk-root"}
NESTED_ID = "AAMk-projects-1"
DEFAULT_TOP = 10


def _addr(a):
    return {"emailAddress": {"name": a.split("@")[0], "address": a}}


def _message(mid, subject, body, folder, sender=SENDER, read=False, categories=None, to=None):
    return {
        "@odata.etag": 'W/"fake"', "id": mid, "subject": subject, "bodyPreview": body[:255],
        "body": {"contentType": "html", "content": body},
        "from": _addr(sender), "sender": _addr(sender),
        "toRecipients": [_addr(t) for t in (to or [USER])], "ccRecipients": [], "bccRecipients": [],
        "replyTo": [], "receivedDateTime": "2026-11-26T19:00:00Z", "sentDateTime": "2026-11-26T19:00:00Z",
        "createdDateTime": "2026-11-26T19:00:00Z", "lastModifiedDateTime": "2026-11-26T19:00:00Z",
        "parentFolderId": folder, "conversationId": "conv-" + mid, "internetMessageId": "<" + mid + "@fake>",
        "webLink": "https://outlook.example.test/" + mid, "importance": "normal", "isRead": read,
        "isDraft": False, "hasAttachments": False, "categories": list(categories or []),
        "flag": {"flagStatus": "notFlagged"},
        "internetMessageHeaders": [
            {"name": "Received", "value": "from mail.example.test by mx.example.test"},
            {"name": "Authentication-Results", "value": "spf=pass; dkim=pass; dmarc=fail action=none"},
            {"name": "Return-Path", "value": "<" + sender + ">"},
        ],
    }


class State:
    def __init__(self):
        self.reset()

    def reset(self):
        self.folders = {
            WELL_KNOWN["inbox"]: {"id": WELL_KNOWN["inbox"], "displayName": "Inbox", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "inbox"},
            WELL_KNOWN["archive"]: {"id": WELL_KNOWN["archive"], "displayName": "Archive", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "archive"},
            WELL_KNOWN["deleteditems"]: {"id": WELL_KNOWN["deleteditems"], "displayName": "Deleted Items", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "deleteditems"},
            WELL_KNOWN["junkemail"]: {"id": WELL_KNOWN["junkemail"], "displayName": "Junk Email", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "junkemail"},
            WELL_KNOWN["sentitems"]: {"id": WELL_KNOWN["sentitems"], "displayName": "Sent Items", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "sentitems"},
            WELL_KNOWN["drafts"]: {"id": WELL_KNOWN["drafts"], "displayName": "Drafts", "parentFolderId": WELL_KNOWN["msgfolderroot"], "wellKnownName": "drafts"},
            NESTED_ID: {"id": NESTED_ID, "displayName": "Projects", "parentFolderId": WELL_KNOWN["inbox"]},
        }
        self.messages = {
            "m-1": _message("m-1", "Project Falcon wire transfer", "<p>Wire the funds today.</p>", WELL_KNOWN["inbox"]),
            "m-2": _message("m-2", "Password expires today", "<p>Reset now.</p>", WELL_KNOWN["inbox"], read=True),
            "m-3": _message("m-3", "Lunch on Friday", "<p>Pizza?</p>", NESTED_ID, read=False),
        }
        self.sent = []
        self.seq = 100
        self.calls = []
        self.rules = [
            {"id": "AQAA-rule-fwd", "displayName": "Forward invoices", "sequence": 2, "isEnabled": True,
             "hasError": False, "isReadOnly": False, "conditions": {"subjectContains": ["invoice"]},
             "exceptions": {}, "actions": {"forwardTo": [_addr("drop@example.test")], "stopProcessingRules": True}},
            {"id": "AQAA-rule-del", "displayName": "Hide alerts", "sequence": 3, "isEnabled": True,
             "hasError": False, "isReadOnly": False, "conditions": {"senderContains": ["alerts"]},
             "exceptions": {}, "actions": {"delete": True}},
        ]
        self.rules_denied = False
        self.users = [{"id": "AAMk-user-alicia", "userPrincipalName": USER, "displayName": "Alicia"},
                      {"id": "AAMk-user-admin", "userPrincipalName": SENDER, "displayName": "Admin"}]
        self.force = None  # (status, body) returned by the next request, then cleared
        self.tokens = [TOKEN]  # bearer tokens the fake accepts (a refresh mints another)
        self.messages["m-4"] = _message("m-4", "Quarterly invoice attached", "<p>See attachments.</p>",
                                        WELL_KNOWN["inbox"])
        self.messages["m-4"]["hasAttachments"] = True
        self.messages["m-4"]["isRead"] = True  # keeps the unread-mail checks on the three seeded messages
        self.attachments = {"m-4": [
            {"@odata.type": "#microsoft.graph.fileAttachment", "id": "AAMk-att-file", "name": "invoice-2026.txt",
             "contentType": "text/plain", "size": 27, "isInline": False, "lastModifiedDateTime": "2026-11-26T19:00:00Z",
             "contentBytes": "SW52b2ljZSAyMDI2OiBwYXkgYWNtZSA0MjA="},
            {"@odata.type": "#microsoft.graph.itemAttachment", "id": "AAMk-att-item", "name": "Forwarded note",
             "contentType": "message/rfc822", "size": 120, "isInline": False,
             "lastModifiedDateTime": "2026-11-26T19:00:00Z"},
            {"@odata.type": "#microsoft.graph.referenceAttachment", "id": "AAMk-att-ref", "name": "shared-plan.docx",
             "contentType": "application/vnd.openxmlformats", "size": 0, "isInline": False,
             "sourceUrl": "https://files.example.test/shared-plan.docx", "providerType": "oneDriveConsumer",
             "permission": "view", "lastModifiedDateTime": "2026-11-26T19:00:00Z"},
        ]}

    def new_id(self, prefix):
        self.seq += 1
        return "{0}-{1}".format(prefix, self.seq)


STATE = State()

# The MIME source the fake returns for GET .../messages/{id}/$value (any known message).
EML_SOURCE = (b"Subject: Quarterly invoice attached\r\nFrom: reporter@contoso.example.test\r\n"
              b"Message-ID: <m-4@fake>\r\n\r\nSee attachments.\r\n")


def _folder_ref(path):
    """Resolve a mailFolders path: 'inbox', an id, or 'inbox/childFolders/<id>' (what the
    connector builds for a folder path). The last folder in the path wins."""
    parts = [p for p in path.split("/") if p]
    if len(parts) >= 3 and parts[-2] == "childFolders":
        return _folder_id(parts[-1])
    if parts and parts[0] == "msgfolderroot" and len(parts) >= 2:
        return _folder_id(parts[-1])
    return _folder_id(parts[0]) if parts else None


def _folder_id(ref):
    """Map a well-known name or an id to a folder id. None if unknown."""
    if ref.lower() in WELL_KNOWN:
        return WELL_KNOWN[ref.lower()]
    return ref if ref in STATE.folders else None


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *args):  # keep test output quiet
        return

    # -- plumbing -------------------------------------------------------------
    def _send(self, status, payload=None, raw=None, ctype="application/json"):
        if raw is not None:
            body = raw.encode() if isinstance(raw, str) else raw
        elif payload is None:
            body = b""
        else:
            body = json.dumps(payload).encode()
        self.send_response(status)
        if body:
            self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _error(self, status, code, message):
        self._send(status, {"error": {"code": code, "message": message}})

    def _auth_ok(self):
        return self.headers.get("Authorization") in {"Bearer " + t for t in STATE.tokens}

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n) if n else b""
        if not raw:
            return None
        return json.loads(raw.decode())

    def _route(self, method):
        url = urlparse(self.path)
        path = unquote(url.path)
        query = parse_qs(url.query)
        body = self._body()
        STATE.calls.append({"method": method, "path": path, "query": query, "has_body": body is not None})
        if not self._auth_ok():
            return self._error(401, "InvalidAuthenticationToken", "Access token is invalid.")
        if STATE.force is not None:
            status, forced = STATE.force
            STATE.force = None
            return self._send(status, forced) if isinstance(forced, dict) else self._send(status, raw=forced, ctype="text/plain")
        if path == "/v1.0/users" and method == "GET":
            return self._send(200, {"value": copy.deepcopy(STATE.users)})
        m = re.match(r"^/v1\.0/users/([^/]+)(/.*)?$", path)
        if path.startswith("/beta/security/threatSubmission/emailThreats"):
            # Captured on the trial tenant: the connector app lacks ThreatSubmission permission.
            return self._send(401, raw="Unauthorized: Required authentication information is either missing or not valid for the resource.", ctype="text/plain")
        if not m:
            return self._error(404, "ResourceNotFound", "Unknown path")
        user, rest = m.group(1), (m.group(2) or "")
        if user != USER and user != SENDER:
            return self._error(404, "ErrorInvalidUser", "The requested user is invalid.")
        return self._user_route(method, user, rest, query, body)

    # -- routes ---------------------------------------------------------------
    def _user_route(self, method, user, rest, query, body):
        top = int((query.get("$top") or [DEFAULT_TOP])[0])
        if rest == "/messages" and method == "GET":
            items = list(STATE.messages.values())
            search = (query.get("$search") or [""])[0].strip('"')
            if search:
                items = [x for x in items if search.lower() in (x["subject"] + " " + x["bodyPreview"]).lower()]
            return self._send(200, {"value": copy.deepcopy(items[:top])})
        if rest == "/sendMail" and method == "POST":
            msg = (body or {}).get("message", {})
            STATE.sent.append(msg)
            sender = user
            to = [r["emailAddress"]["address"] for r in msg.get("toRecipients", [])]
            for addr in to:
                if addr == USER:  # deliver into the lab mailbox Inbox
                    mid = STATE.new_id("m")
                    STATE.messages[mid] = _message(mid, msg.get("subject", ""),
                                                   msg.get("body", {}).get("content", ""),
                                                   WELL_KNOWN["inbox"], sender=sender)
            return self._send(202)

        mm = re.match(r"^(?:/mailFolders/[^/]+)?/messages/([^/]+)/attachments(/([^/]+)(/\$value)?)?$", rest)
        if mm:
            mid, aid, value = mm.group(1), mm.group(3), mm.group(4)
            if mid not in STATE.messages:
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            items = STATE.attachments.get(mid, [])
            if aid is None and method == "GET":
                return self._send(200, {"value": copy.deepcopy(items)})
            found = [a for a in items if a["id"] == aid]
            if not found or method != "GET":
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            att = found[0]
            if value:
                if att["@odata.type"] != "#microsoft.graph.itemAttachment":
                    return self._error(400, "ErrorInvalidRequest", "Value is only available for item attachments.")
                return self._send(200, raw=b"Subject: Forwarded note\r\nFrom: admin@contoso.example.test\r\n\r\nNote body.\r\n", ctype="message/rfc822")
            return self._send(200, copy.deepcopy(att))

        if rest == "/mailFolders/inbox/messageRules" and method == "GET":
            if STATE.rules_denied:
                return self._error(403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.")
            return self._send(200, {"value": copy.deepcopy(STATE.rules)})

        mm = re.match(r"^/mailFolders/inbox/messageRules/([^/]+)$", rest)
        if mm and method == "DELETE":
            before = len(STATE.rules)
            STATE.rules = [r for r in STATE.rules if r["id"] != mm.group(1)]
            if len(STATE.rules) == before:
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            return self._send(204)

        mm = re.match(r"^/mailFolders/msgfolderroot/childFolders$", rest)
        if mm and method == "GET":
            kids = [f for f in STATE.folders.values() if f.get("parentFolderId") == WELL_KNOWN["msgfolderroot"]]
            return self._send(200, {"value": kids[:top]})

        mm = re.match(r"^/mailFolders/([^/]+)/childFolders$", rest)
        if mm and method == "GET":
            fid = _folder_id(mm.group(1))
            if not fid:
                return self._error(404, "ErrorItemNotFound", "The specified folder was not found.")
            kids = [f for f in STATE.folders.values() if f.get("parentFolderId") == fid]
            return self._send(200, {"value": kids[:top]})

        mm = re.match(r"^/mailFolders/(.+)/messages$", rest)
        if mm and method == "GET":
            fid = _folder_ref(mm.group(1))
            if not fid:
                return self._error(404, "ErrorItemNotFound", "The specified folder was not found.")
            items = [x for x in STATE.messages.values() if x["parentFolderId"] == fid]
            flt = (query.get("$filter") or [""])[0]
            if "isRead eq false" in flt:
                items = [x for x in items if not x["isRead"]]
            search = (query.get("$search") or [""])[0].strip('"')
            if search:
                items = [x for x in items if search.lower() in (x["subject"] + " " + x["bodyPreview"]).lower()]
            return self._send(200, {"value": copy.deepcopy(items[:top])})

        mm = re.match(r"^/mailFolders/(.+)$", rest)
        if mm and method == "GET" and "/" not in mm.group(1) or (mm and method == "GET" and mm.group(1).count("/") >= 2 and mm.group(1).split("/")[-2] == "childFolders"):
            fid = _folder_ref(mm.group(1))
            if not fid:
                return self._error(404, "ErrorItemNotFound", "The specified folder was not found.")
            return self._send(200, dict(STATE.folders[fid], id=fid))

        if rest == "/mailFolders" and method == "GET":
            return self._send(200, {"value": list(STATE.folders.values())})

        mm = re.match(r"^/mailFolders/(.+)/messages/([^/]+)$", rest)
        if mm and method == "DELETE":
            if mm.group(2) not in STATE.messages:
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            del STATE.messages[mm.group(2)]
            return self._send(204)

        mm = re.match(r"^/messages/([^/]+)/\$value$", rest)
        if mm and method == "GET":
            if mm.group(1) not in STATE.messages:
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            return self._send(200, raw=EML_SOURCE, ctype="message/rfc822")

        mm = re.match(r"^/messages/([^/]+)(/(move|copy|forward|reply))?$", rest)
        if mm:
            mid, action = mm.group(1), mm.group(3)
            if mid not in STATE.messages:
                return self._error(404, "ErrorItemNotFound", "The specified object was not found in the store.")
            msg = STATE.messages[mid]
            if method == "GET" and not action:
                return self._send(200, copy.deepcopy(msg))
            if method == "PATCH" and not action:
                msg["categories"] = list((body or {}).get("categories", []))
                return self._send(200, copy.deepcopy(msg))
            if method == "DELETE" and not action:
                del STATE.messages[mid]
                return self._send(204)
            if action in ("move", "copy"):
                dest = _folder_id((body or {}).get("destinationId", ""))
                if not dest:
                    return self._error(400, "ErrorInvalidRecipients", "Destination folder not found.")
                if action == "move":
                    msg["parentFolderId"] = dest
                    return self._send(201, copy.deepcopy(msg))
                new_id = STATE.new_id("m")
                clone = dict(copy.deepcopy(msg), id=new_id, parentFolderId=dest)
                STATE.messages[new_id] = clone
                return self._send(201, clone)
            if action == "forward" and method == "POST":
                return self._send(202)
            if action == "reply" and method == "POST":
                return self._send(202)

        return self._error(404, "ResourceNotFound", "Unknown route: {0} {1}".format(method, rest))

    def do_GET(self):
        self._route("GET")

    def do_POST(self):
        self._route("POST")

    def do_PATCH(self):
        self._route("PATCH")

    def do_DELETE(self):
        self._route("DELETE")


class FakeGraph:
    """Context-managed server. ``base`` is the URL to put in the connector's resource."""

    def __enter__(self):
        STATE.reset()
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.base = "http://127.0.0.1:{0}".format(self.server.server_address[1])
        self.thread = threading.Thread(target=self.server.serve_forever, args=(0.01,), daemon=True)
        self.thread.start()
        return self

    def __exit__(self, *exc):
        self.server.shutdown()
        self.server.server_close()
        return False

    @property
    def state(self):
        return STATE

    @property
    def token(self):
        return TOKEN
