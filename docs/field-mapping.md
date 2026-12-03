---
title: 'Field mapping: graph-mail ingestion to SOAR alerts'
category: connectors
status: reference
source: hand-written
topics:
- field-mapping
- ingestion
- data-ingestion
- alerts
- graph-mail
summary: 'What the graph-mail ingestion playbook maps into the FortiSOAR alerts module:
  mapped fields with the approved type/status maps and sourceId prefixes, the full
  unmapped vendor-field inventory preserved in sourcedata, and the mapping decisions.'
---

# Field mapping: Microsoft Graph Mail v2 → SOAR alerts

What the data-ingestion playbook maps from reported Outlook messages (via the
connector's `search_emails` against the wizard's mailbox + folder) into the
FortiSOAR `alerts` module, what it deliberately does not map, and where everything
else lives. Evidence basis: every alert's stored `sourcedata` on a live 8.0.1
appliance (48 messages, 40 distinct keys); the ingestion spec is
`playbooks/ingestion_spec.py` with two post-processing passes (`connector_fetch`
swaps the Fetch step to the connector operation; `connector_ingest` overrides
`sourceId`; `connector_attach` adds the Attach EML child playbook).

## Mapped fields

| SOAR field | Vendor source | Notes |
|---|---|---|
| `name` | `subject` | truncated to 250 chars; "Untitled message" when absent |
| `sourceId` | `mailbox` : `internetMessageId` | post-processing override: lower-cased mailbox UPN joined with the MIME Message-ID, falling back to the Graph item `id`. One message reported from two mailboxes yields two distinct alerts |
| `source` | connector label | "Microsoft Graph Mail v2" |
| `severity` | (none) | **deliberately unmapped** (no `severity` field): every message lands Medium. A message is not severity-classified; the closest vendor signal (`importance`) reads `normal` on every stored alert |
| `description` | composed Jinja | sender address, `receivedDateTime`, `isRead` flag, attachment names, `bodyPreview` truncated to 300 chars: all HTML-escaped |
| `sourcedata` | full Outlook message JSON | the complete Graph `message` resource |
| `state` | (none) | create-only `New` (AlertState); never reset on update |
| `status` | (none) | create-only `Open`; the message has no vendor alert lifecycle |
| `type` | (static) | static `Phishing` via `type_expr="'Phishing'"`: every alert this source creates is a user-reported message from the report-phishing flow, so the type supports use-case routing |

**On create only**: the `Attach EML` workflow_reference step finds the new alert by
`sourceId`, checks it was created in this run, fetches the full message as `.eml`
(`get_message_eml`) and links it as a record attachment. Analyst status is
preserved; nothing else on the record is touched.

## Unmapped vendor fields (all preserved in `sourcedata`)

- **Recipients / conversation**: `toRecipients[]`, `ccRecipients[]`, `bccRecipients[]`, `replyTo[]`, `sender`, `conversationId`, `conversationIndex`, `parentFolderId`, `changeKey`
- **Body**: `body` (`content`, `contentType`), `bodyPreview` (also summarized in the description), `uniqueBody`-style content fields
- **Flags / state**: `isRead`, `isDraft`, `flag` (`flagStatus` = notFlagged on every stored alert), `importance`, `inferenceClassification` (focused), `isDeliveryReceiptRequested`, `isReadReceiptRequested`, `categories[]`
- **Attachment metadata**: `attachments[]` (`name`, `contentType`, `size`, `isInline`, `contentId`, `contentLocation`): the binaries are linked via the Attach EML child, not the field mapping
- **Timing / ids**: `createdDateTime`, `sentDateTime`, `receivedDateTime`, `lastModifiedDateTime` (the watermark field), `id`, `internetMessageId`, `size`, `webLink`

The alerts module on this schema has no columns for these; they ride in
`sourcedata` verbatim.

## Mapping decisions (approved 2026-12-03)

1. **`type`** is static `Phishing`: every alert this source creates is a
   user-reported message (the report-phishing flow), so a fixed type makes
   use-case routing possible. Implemented as `type_expr="'Phishing'"` +
   `type_map`/`default_type` all `Phishing`.
2. **`status`** stays create-only `Open`: the message has no vendor alert
   lifecycle (read state changes do not move `lastModifiedDateTime`, so they do
   not even re-enter the pull window).
3. **`sourceId`** keeps its composite form (`mailbox:internetMessageId`): it is
   already unique across sources, so no prefix applies.
4. **`severity` from `importance`** was not taken up: `importance` is `normal`
   across every stored alert, so a mapping would change nothing today. Severity
   stays `Medium`; revisit only if real data shows variance.
