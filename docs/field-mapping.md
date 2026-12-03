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
| `type` | (none) | **NOT mapped**: lands on the platform default "Other / Unknown". See decisions |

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

## Decisions pending

1. **`type`**: the message itself carries no type signal, but every alert this
   source creates is a user-reported message: a static `Phishing` mapping for the
   whole source is defensible and would make use-case routing possible.
2. **`severity` from `importance`**: `importance` is `normal` across the stored
   alerts, so mapping it would change nothing today; leave severity at Medium.
