# Permissions per operation: Microsoft Graph Mail v2

Each row is derived from the requests this operation makes (recorded against a real tenant, see `tests/mockpack`) matched to Microsoft's published endpoint-to-permission map. Admin consent is required for application permissions.

| Operation | Calls | Application permission (client credentials) | Delegated permission |
|---|---|---|---|
| Get Unread Emails (`get_unread_emails`) | `GET /users/{id}/mailfolders/drafts`<br>`GET /users/{id}/mailfolders/{id}`<br>`GET /users/{id}/mailfolders/inbox` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Search Emails (`search_emails`) | `GET /users/{id}/mailfolders/inbox`<br>`GET /users/{id}/mailfolders/{id}`<br>`GET /users/{id}/mailfolders/{id}` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Get Folders (`get_folders`) | `GET /users/{id}/mailfolders/msgfolderroot/childfolders` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Get Child Folders (`get_child_folders`) | `GET /users/{id}/mailfolders/inbox`<br>`GET /users/{id}/mailfolders/{id}`<br>`GET /users/{id}/mailfolders/archive` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Move Email (`move_email`) | `GET /users/{id}/mailfolders/archive`<br>`POST /users/{id}/messages/{id}/move` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Copy Email (`copy_email`) | `GET /users/{id}/mailfolders/archive`<br>`POST /users/{id}/messages/{id}/copy` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Delete Email (`delete_email`) | `GET /users/{id}/mailfolders/inbox`<br>`DELETE /users/{id}/mailfolders/{id}` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| Delete Messages (Bulk) (`delete_messages_bulk`) | `DELETE /users/{id}/messages/{id}`<br>`DELETE /users/{id}/messages/{id}` | **Mail.ReadWrite** | **Mail.ReadWrite** |
| Get Email Templates (`get_email_templates`) | n/a | none: runs locally, no Microsoft call | n/a |
| Send Email (`send_email`) | `POST /users/{id}/sendmail` | **Mail.Send** | **Mail.Send** |
| Forward Email (`forward_email`) | `POST /users/{id}/messages/{id}/forward` | **Mail.Send** | **Mail.Send** |
| Send Mail as Reply (`send_email_as_reply`) | `POST /users/{id}/messages/{id}/reply` | **Mail.Send** | **Mail.Send** |
| Create Email Threat Submission (`create_email_threat_submission`) | `POST /security/threatsubmission/emailthreats` | **ThreatSubmission.ReadWrite.All** | **ThreatSubmission.ReadWrite**, ThreatSubmission.ReadWrite.All |
| Get Email Categories (`get_email_categories`) | `GET /users/{id}/messages/{id}` | **Mail.Read**, Mail.ReadBasic.All | **Mail.Read**, Mail.ReadBasic |
| Add Email Category (`add_email_category`) | `GET /users/{id}/messages/{id}`<br>`PATCH /users/{id}/messages/{id}` | **Mail.Read**, Mail.ReadBasic.All, **Mail.ReadWrite** | **Mail.Read**, Mail.ReadBasic, **Mail.ReadWrite** |
| Remove Email Category (`remove_email_category`) | `GET /users/{id}/messages/{id}`<br>`PATCH /users/{id}/messages/{id}` | **Mail.Read**, Mail.ReadBasic.All, **Mail.ReadWrite** | **Mail.Read**, Mail.ReadBasic, **Mail.ReadWrite** |
| Execute an API Request (`execute_api_request`) | `GET /users/{id}/messages`<br>`GET /users/{id}/mailfolders/inbox/messagerules` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read, **MailboxSettings.Read** | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read, **MailboxSettings.Read** |
| Get Message (`get_message`) | `GET /users/{id}/messages/{id}` | **Mail.Read**, Mail.ReadBasic.All | **Mail.Read**, Mail.ReadBasic |
| List Attachments (`list_attachments`) | `GET /users/{id}/messages/{id}/attachments`<br>`GET /users/{id}/messages/{id}/attachments` | **Mail.Read** | **Mail.Read** |
| Get Attachment (`get_attachment`) | `GET /users/{id}/messages/{id}/attachments/{id}` | not in Microsoft's published permissions map: check the Microsoft Learn page for this API before granting | n/a |
| Get Message as EML (`get_message_eml`) | `GET /users/{id}/messages/{id}`<br>`GET /users/{id}/messages/{id}/$value` | **Mail.Read**, Mail.ReadBasic.All | **Mail.Read**, Mail.ReadBasic |
| List Inbox Rules (`list_inbox_rules`) | `GET /users/{id}/mailfolders/inbox/messagerules` | **MailboxSettings.Read** | **MailboxSettings.Read** |
| Delete Inbox Rule (`delete_inbox_rule`) | `DELETE /users/{id}/mailfolders/inbox/messagerules/{id}` | **MailboxSettings.ReadWrite** | **MailboxSettings.ReadWrite** |
| List Mailbox Users (`list_mailbox_users`) | `GET /users` | **User.ReadBasic.All**, **User.ReadWrite.All**, DeviceManagementApps.Read.All, DeviceManagementApps.ReadWrite.All, DeviceManagementConfiguration.Read.All, DeviceManagementConfiguration.ReadWrite.All, DeviceManagementManagedDevices.Read.All, DeviceManagementManagedDevices.ReadWrite.All, DeviceManagementServiceConfig.Read.All, DeviceManagementServiceConfig.ReadWrite.All, Directory.Read.All, Directory.ReadWrite.All, User.Read.All, User.ReadWrite.CrossCloud | **User.ReadBasic.All**, **User.ReadWrite.All**, DeviceManagementApps.Read.All, DeviceManagementApps.ReadWrite.All, DeviceManagementConfiguration.Read.All, DeviceManagementConfiguration.ReadWrite.All, DeviceManagementManagedDevices.Read.All, DeviceManagementManagedDevices.ReadWrite.All, DeviceManagementServiceConfig.Read.All, DeviceManagementServiceConfig.ReadWrite.All, Directory.Read.All, Directory.ReadWrite.All, User.Read.All |
| List Mail Folder Paths (`list_mail_folder_paths`) | `GET /users/{id}/mailfolders/msgfolderroot/childfolders`<br>`GET /users/{id}/mailfolders/{id}`<br>`GET /users/{id}/mailfolders/{id}` | **Mail.ReadBasic.All**, **Mail.ReadWrite**, Mail.Read | **Mail.ReadBasic**, **Mail.ReadWrite**, Mail.Read |
| List Inbox Rule Choices (`list_inbox_rule_choices`) | `GET /users/{id}/mailfolders/inbox/messagerules` | **MailboxSettings.Read** | **MailboxSettings.Read** |

Bold permissions are the least privileged Microsoft lists for that call; any other permission listed beside it also works. Grant the narrowest set for the operations you use, then give admin consent.
