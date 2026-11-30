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
   `https://graph.microsoft.com`, Tenant ID, Client ID, Client Secret, Verify SSL on. Run Health Check.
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

## Make targets

- `make test`: offline suite with the coverage gate (`COV_MIN`, default 80). No tenant call; the msal token endpoint is faked.
- `make seed INSTANCE=<alias> LIVE_ENV=<envrun file>`: writes `scratch/seed.json` (gitignored): the probe messages
  (categories and copy, forward and reply, move, delete, bulk delete, the two triage messages), two attachment
  probes, a forwarding rule and one alert. It refuses a mailbox on the protected list (`GRAPH_MAIL_PROTECTED_PREFIXES`,
  default `bob`). Run it before every live run: the ops and branches consume the probes.
- `make live INSTANCE=<alias> LIVE_ENV=<envrun file>`: runs `live.yaml` (reads, writes on the probes, expected
  refusals and the playbook branches) through `pyfsr.connector_live`.
- `make purge-partial INSTANCE=<alias> LIVE_ENV=<envrun file>`: the purge partial close-out, which deletes one probe
  copy while the purge waits at its approval gate. The harness cannot express that step.
