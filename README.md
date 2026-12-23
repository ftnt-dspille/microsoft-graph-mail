# Microsoft Graph Mail v2 - FortiSOAR connector

Microsoft Graph integration with Outlook: read, search, send (including attachments), triage and clean up
mail in a user's or an organisation's mailboxes. Mailbox rules, threat submissions and bulk message
deletion are included. Application permissions with a client secret by default; delegated sign-in is also
supported.

## Setting up a test environment

1. Tenant and licences. Exchange Online mailboxes for the test users. The lab used a Microsoft 365 E5 trial with
   three licensed test users. Threat submissions need Defender for Office 365 in the tenant.
2. Create at least two test mailboxes (`user@example.com` style UPNs in your env file): a recipient and a
   sender. The sender is also the address that seed mail comes from.
3. Entra ID > App registrations > New registration (single tenant). Certificates & secrets > New client
   secret.
4. API permissions > Microsoft Graph > Application permissions, then Grant admin consent:
   - `Mail.ReadWrite` (read, search, move and delete) and `Mail.Send` (send). Application permissions reach
     every mailbox in the tenant, so limit them with an Exchange application access policy in a shared tenant.
   - `User.Read.All` for user lookups.
   - `MailboxSettings.ReadWrite` for mailbox rules. Without it the rule calls return ErrorAccessDenied.
   - `ThreatSubmission.ReadWrite.All` for the threat-submission operation. Without it the call returns
     Unauthorized.
   A 403 or Unauthorized response names the missing role, so add roles from that message.
5. Configure the connector: Get Access Token `Without a User - Application Permission`, Server URL
   `https://graph.microsoft.com`, Tenant ID, Client ID, Client Secret, Verify SSL on. Run Health Check. Authority Base URL (override): leave empty (set it, and Server URL, to a mock
   server for demos and tests; the authority must be https).
   For the lab box, `tools/setup_box_config.py --env <env-file>` creates or refreshes this configuration.
6. Seed mail. `tools/seed_mailboxes.py` sends a themed campaign (a wire-transfer request, two credential
   phishes, an invoice scam and three benign messages) to each recipient. Every body carries a run tag, so
   `--verify --tag=<tag>` counts how many arrived. Set `M365_SEED_FROM` and `M365_SEED_TO` in your env file.
   `tools/seed_mailbox_rule.py seed --env <env-file>` creates a suspicious inbox rule on the test mailbox for the mailbox-rule
   forensics branch, and `remove --env <env-file>` deletes it.
7. Offline tests: `python3 -m venv .venv`, `uv pip install --python .venv/bin/python -r requirements.txt pytest`,
   then `.venv/bin/python -m pytest -q`. The suite runs against a loopback Graph fake; two tests skip in an offline run.
8. Live runs: `tools/capture_graph_mail.py` captures fixtures through the installed connector;
   `tools/live_runs.py` runs the playbook branches on the box. The playbooks are in `playbooks/`; compile with
   `python3 playbooks/build.py`.
9. Known limits. Sixteen operations ran live on version 1.5.0. Operations added in 3.0.x, such as bulk message
   deletion, have no live run on record. The purge branch that removes reported phishing mail needs the
   microsoft-graph-api-security connector, and its live run is not recorded.

## Data ingestion (Data Ingestion Wizard)

`playbooks/ingestion.yaml` is the wizard collection "Sample - Microsoft Graph Mail v2 Ingestion - 3.0.6". A
reported-phishing mailbox folder becomes FortiSOAR alerts, one per message:

- the wizard's Start form takes the mailbox (`Mailbox (UPN)`, required) and the folder (`Folder`, Inbox by default);
  nothing is hard-coded. Fetch is the connector's Search Emails operation, with `lastModifiedDateTime` at or after the
  watermark (not yet live-verified; check C3 proves it), `mark_read`, `parse_inline` and `download_attachments` off,
  and the cap as the limit;
- each message is upserted as an alert keyed on `sourceId`: `<mailbox>:<internetMessageId>`, with the mailbox
  lower-cased, so one message forwarded to two mailboxes keeps two alerts. When `internetMessageId` is empty the key is
  `<mailbox>:<Graph message id>` (the Jinja in Create Record does the fallback). Re-reading a message updates its alert
  in place (see Migration below);
- the name is the subject (`Untitled message` when empty, at most 250 characters); severity is Medium; state and
  status are set on create only, so triage is kept;
- the description lists the sender, the received time, `isRead`, the attachment count and names, and a body preview,
  each escaped;
- the watermark advances only after the alerts are written; a window of 500 or more messages fails the run; the first
  run reads 7 days back; the lag is 60 seconds; the schedule is created disabled.

Known gaps (see `release_notes.md`): the `lastModifiedDateTime` window is not yet live-verified (check C3 of
`make ingestion` is its proof). The `.eml` attach below is not yet live-verified either. Fetch runs with
`download_attachments` off, so no attachment bytes reach the connector's temp folder.

Attach EML (create only; NOT YET LIVE-VERIFIED on a box). After Create Record, the Attach EML step runs the child
playbook `Microsoft Graph Mail v2 > Attach EML` once per message. The child finds the alert by `sourceId` and compares
its `createDate` with `run_started` (captured in Configuration before the upsert, one second early). Only an alert this
run created gets `get_message_eml`, and the stored `.eml` is linked to the alert with `update_record` `link:
{attachments: [...]}`, which appends. An updated alert is never re-attached, and the update branch stops at the
child's terminal step. Both connector steps are fail-soft, so an attach error does not stop the upsert or the watermark.
Not yet verified on a box: the `createDate` comparison, the find_record list the child reads, and the link. The live
check still to add is: a new alert gets one `.eml`, and a re-pull of the same message adds none. `tools/live_ingestion.py`
has no attach check yet.

Migration from 3.0.3. Alerts created by 3.0.3 carry the bare `internetMessageId` as `sourceId`. 3.0.4 keys on
`<mailbox>:<internetMessageId>`, so the first pull after the upgrade does not match them and creates one more alert per
message. That new alert is a create, so it gets the `.eml`. Close or delete the older 3.0.3 alerts by hand; the
collection does not do it.

The collection is generated: `playbooks/ingestion_spec.py` builds it from `fsr_playbooks.ingestion_template` in the
framework repo, replacing the template's REST stand-in with Search Emails. Regenerate with the framework's interpreter,
then `python3 playbooks/build.py`, which compiles both YAML sources into `playbooks/playbooks.json`.

Live checks (written, not yet run on a box): `make ingestion-setup INSTANCE=<alias> LIVE_ENV=<envrun file>` sets the
wizard up with the schedule disabled; `make ingestion INSTANCE=<alias> LIVE_ENV=<envrun file>` runs the first pull, a
re-pull, an in-place read-state update (restored afterwards) and the mapping preview. The envrun file sets
`LIVE_MAILBOX` (and optionally `LIVE_FOLDER`); the same mailbox goes into the wizard's Start form.

## Make targets

- `make test`: offline suite with the coverage gate (`COV_MIN`, default 80). No tenant call; the msal token endpoint is faked.
- `make seed INSTANCE=<alias> LIVE_ENV=<envrun file>`: writes `scratch/seed.json` (gitignored): the probe messages
  (categories and copy, forward and reply, move, delete, bulk delete, the two triage messages), two attachment
  probes, a forwarding rule and one alert. It refuses a mailbox on the protected list (`GRAPH_MAIL_PROTECTED_PREFIXES`,
  default `bob`). Run it before every live run: the ops and branches consume the probes.
- `make live INSTANCE=<alias> LIVE_ENV=<envrun file>`: runs `live.yaml` (reads, writes on the probes, expected
  refusals and the playbook branches) through `pyfsr.connector_live`.
- `make ingestion-setup INSTANCE=<alias> LIVE_ENV=<envrun file>`: sets up the Data Ingestion Wizard with the schedule disabled.
- `make ingestion INSTANCE=<alias> LIVE_ENV=<envrun file>`: live checks C1 to C4 of the ingestion collection (see above).
- `make purge-partial INSTANCE=<alias> LIVE_ENV=<envrun file>`: the purge partial close-out, which deletes one probe
  copy while the purge waits at its approval gate. The harness cannot express that step.

The exact permission each operation needs, with the requests it makes: [docs/permissions.md](docs/permissions.md).
