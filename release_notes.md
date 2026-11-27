# Release notes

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