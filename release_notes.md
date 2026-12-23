# Release notes

## 3.0.7

- Optional base-URL override fields (leave empty for the real service; set to a mock server for demos and tests). With the fields empty nothing changes.

## 3.0.6

Sample playbooks now cover every operation: 14 per-operation playbooks were added beside the existing use-case playbooks. Each one takes its operation's parameters as typed inputs, makes one connector call and returns a summary. Operations whose fields depend on a type are pinned to their first type in the sample. The sample collection is renamed to "Sample - Microsoft Graph Mail v2 - 3.0.6".

No connector code changed. Verification: offline tests and compile/validate. The generated per-operation playbooks carry no mock_result and are left out of the playbook checks in tests/test_playbooks.py. The new playbooks have not been run against a live box.

## 3.0.5

- A 401, or a 403 whose body says the token lacks a permission ("Access to this API requires the following permissions: '...'"), refreshes the access token once and retries once - a token minted before a consent change lacks the new permission until it expires. A 403 without that marker (a real authorization denial) is not retried.

## 3.0.4

- Search Emails has a Download Attachments parameter, on by default, so existing playbooks behave as before. Off returns each message's attachments as metadata (id, name, contentType, size and Graph's other attachment fields, without the bytes) and writes nothing to the temp folder. Inline images are still embedded in the body when Parse Inline Images is on. The ingestion Fetch runs with it off.
- New operation Get Message as EML (get_message_eml): fetches GET /messages/{id}/$value and stores it in the FortiSOAR file store as an attachment. It returns the attachment IRI as @id, with name, size, sha256, message_id and cyops_file_path. The ingestion collection attaches it on create only: an Attach EML step after Create Record runs a child playbook that attaches the .eml to an alert only when this run created that alert (createDate at or after run_started), never on an update. NOT YET LIVE-VERIFIED on a box: the upload's @id, the createDate check and the link.
- Ingestion window: the Fetch filter is lastModifiedDateTime instead of receivedDateTime, so a read-state change (which moves lastModifiedDateTime) reaches its alert while the message is inside the window. NOT YET LIVE-VERIFIED: the live run's C3 check is the proof.
- Ingestion sourceId is now "<mailbox>:<internetMessageId>" (mailbox lower-cased), or "<mailbox>:<Graph message id>" when internetMessageId is empty. The same message in two mailboxes no longer collides. Migration: see the note below.
- Build: playbooks/build.py also compiles with --lax when the fsrpb catalog copy lacks a parameter the source uses ("[unknown_param]"), not only when it lacks the connector. The warnings are printed. The catalog copy in .cache/ predates this release, so the download_attachments warning stays until the catalog is refreshed on a box.
- Migration from 3.0.3: alerts created by 3.0.3 carry the bare internetMessageId as sourceId and are not matched by 3.0.4's mailbox-prefixed key. The first pull after the upgrade creates one more alert per message (that new alert gets the .eml); close or delete the older 3.0.3 alerts by hand.
- tools/live_runs.py reads its VERSION from info.json (it was a stale 3.0.2 copy).
- Known gaps in this release: the lastModifiedDateTime window and the .eml attach (above) are not yet live-verified; the live ingestion checks have no attach check yet.

## 3.0.3

- Data Ingestion Wizard collection "Sample - Microsoft Graph Mail v2 Ingestion - 3.0.3" (playbooks/ingestion.yaml): a reported-phishing mailbox folder becomes FortiSOAR alerts, one per message. Fetch runs Search Emails on the mailbox and folder the wizard's Start form names (Mailbox (UPN) required, Folder defaults to Inbox) for messages received since the watermark, up to 500 per run (a window that reaches the cap fails the run). Each message is upserted as an alert keyed on sourceId: its internetMessageId, or the Graph message id when internetMessageId is empty. Name is the subject (Untitled message when empty); severity is Medium; state and status are create-only. The description carries the sender, the received time, isRead, the attachment count and names, and a body preview, all escaped. The schedule is created disabled. Backfill 7 days, lag 60 seconds.
- Known gaps in this release: receivedDateTime does not change when a message is read, so a read-state change reaches its alert only while the message is still inside the window; and Search Emails downloads the bytes of file attachments into the connector's temp folder for messages with attachments, even with Parse Inline Images off. Ingestion does not write those bytes to FortiSOAR records.

## 3.0.2

- Configuration loading no longer calls config.read on the connector configuration, which opened files named after its section names from the working directory.
- Offline auth tests with the token endpoint faked; coverage gate back to 80.

## 3.0.1

- Dropdowns from the tenant: every mailbox field (User ID) lists the tenant's users; Folder Path fields list the mailbox folders, nested as Parent/Child; Delete Inbox Rule lists the mailbox's rules as Name [rule id]. The dropdowns are fed by the hidden operations List Mailbox Users, List Mail Folder Paths and List Inbox Rule Choices. A bare rule ID still works.
- Search Emails has an All Folders source: it reads the whole mailbox in one call (the mailbox-wide message list, what graph_dev searched) and hides the folder field.
- Delete Inbox Rule accepts the dropdown value (Name [rule id]) as well as the bare ID.

## 3.0.0

- New operation: Delete Messages (Bulk) (`delete_messages_bulk`). Ported from microsoft-graph_dev `del_message_bulk`. Takes up to 200 `{user_id, message_id}` pairs across any mailboxes and deletes each one. A message that fails (already gone, forbidden, throttled) is listed in `Error_List` and the rest still run; only a malformed list is refused before any request.
- Parity check against microsoft-graph_dev mail ops: single delete (`del_message`) is covered by `delete_email`; search (`search_message`) is covered by `search_emails`, which reads one folder per call (the Inbox by default), and by its All Folders source from 3.0.1.
- New playbook: Purge Reported Phishing Mail (moved from microsoft-graph_dev and rewired to this connector). It searches the reported subject per mailbox, asks for approval, bulk-deletes the matches and comments on the alert through microsoft-graph-api-security-v2 `add_alert_comment`.

# Release notes

## 2.0.0

- Renamed the connector to `microsoft-graph-mail-v2` (label "Microsoft Graph Mail v2"). It was `microsoft-graph-mail`. Install `microsoft-graph-mail-v2` alongside `microsoft-graph-mail`: this is a separate connector, not an upgrade in place, and `microsoft-graph-mail` and its configurations are left as they are.
- Sample playbooks moved to the collection "s - Microsoft Graph Mail v2 (lab)", so they do not overwrite the `microsoft-graph-mail` playbooks.

## 1.6.1

- Numeric ids are accepted. FortiSOAR's Jinja renders "1" as the integer 1; the input models now coerce it to a string instead of failing validation.
- Live fixtures re-sanitised: tenant, user and message GUIDs, a real sender address inside a base64 `fileContent`, capture timestamps and a routable IP are replaced with placeholders. The offline sanitize check now decodes base64 tokens as well.

## 1.6.0

#### What's New
- `Get Message` returns one message with its internet message headers (`internetMessageHeaders`, for phishing triage), body, and attachment metadata.
- `List Attachments` lists a message's attachments as metadata (name, type, size, inline flag). Attachment bytes are not returned.
- `Get Attachment` fetches one attachment. File attachments and item attachments (saved as `.eml`) are stored in the FortiSOAR file store and returned with `cyops_file_path` and a SHA-256. Reference attachments (links to cloud files) are not downloaded; `sourceUrl` is returned.
- `List Inbox Rules` and `Delete Inbox Rule` for business email compromise (BEC) cleanup. Each rule carries `forwardsOrRedirects` and `deletesMail` flags.
- Every operation has a pydantic input model and output model. Parameters are checked before any request, so a missing `message_id` fails with a clear message and no call to Graph.
- Each operation has a live success capture and a live error mock. The offline suite checks that every operation has both, and that an error mock replays through the connector.

#### What's Changed
- Phishing report triage fetches the reported message with `Get Message` instead of a raw `Execute an API Request`.
- Mailbox rule forensics lists and removes forwarding rules with `List Inbox Rules` and `Delete Inbox Rule`.

## 1.5.1

#### What's Fixed
- Folder paths accept Graph's well-known folder names (`wellKnownName`) as well as the Outlook display names. `junkemail`, `deleteditems` and `sentitems` used to fail with "No such folder exist" (only the display names `Junk Email`, `Deleted Items`, `Sent Items` worked). Also accepted: `drafts`, `inbox`, `archive`, `outbox`, `clutter`, `conflicts`, `conversationhistory`, `localfailures`, `msgfolderroot`, `recoverableitemsdeletions`, `scheduled`, `searchfolders`, `serverfailures`, `syncissues`. Matching is case-insensitive.
- Behaviour change: a root-level user folder whose name matches a well-known name (for example a folder called `Scheduled`) is now matched to the well-known folder. Reach the user folder by its folder id with the `Folder ID` source.

## 1.5.0 (lab revamp, not released)

#### What's Fixed
- `Source Folder` was never read by the code: `Folder ID` and `Folder Path` were both resolved as paths, so a nested folder id failed. Folder ID now takes the value as an id (or well-known name).
- With no folder selected the URL was built with the bare word `Inbox` (`/users/<upn>Inbox/messages`), so unread and search without a folder failed. The default is now the Inbox endpoint.
- `Get Child Folders` with no folder id crashed; it now lists the mailbox root.
- Failed Graph calls always raise. A non-JSON error body or a JSON body without an `error` object used to return None or a JSON decode error.
- `Send Email` without a subject sent the text `None`; without a body it crashed on the preview. Both default to empty.
- `Execute an API Request` sent the literal body `null` on GET and DELETE.
- `Get Email Categories` returns `email_address` as well as the historical `emai_address` key.

#### What's New
- Typed output models for all 16 operations, validated against sanitised live captures on FortiSOAR 8.0.1.
- Offline suite over a stateful loopback Graph fake.

#### What's Improved
#### Following enhancements have been made to the Microsoft Graph Mail connector in version 1.4.0: 
- Added support for `Email Templates` in the action `Send Email` (only available in FortiSOAR™ v7.6.5 and later).
- Added a new parameter `Body Type` for the action `Send Email` with the following options:
    - `Rich Text`
    - `Email Template`
- Resolved an issue where email attachments were being ingested during the data ingestion wizard setup.
#### What's Fixed
- Fixed an issue where inline images were not being extracted as attachments.