"""Pydantic models for every operation's output.

Used by tests (fixtures captured from the live tenant must validate) and by
playbook mock_result checks. The connector itself returns plain dicts; these
models are the contract. Extra keys are allowed so a Graph field added later
does not break a playbook. Where a live capture was refused by the tenant
(see fixtures/live and the README), the model is typed from the Graph
reference and the test asserts the captured error instead.
"""
from __future__ import annotations

import re
from typing import Any, Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, TypeAdapter, field_validator


class _Out(BaseModel):
    model_config = ConfigDict(extra="allow", populate_by_name=True)


class EmailAddress(_Out):
    name: Optional[str] = None
    address: Optional[str] = None


class Recipient(_Out):
    emailAddress: EmailAddress


class Body(_Out):
    contentType: Optional[str] = None
    content: Optional[str] = None


class Flag(_Out):
    flagStatus: Optional[str] = None


class Folder(_Out):
    id: str
    displayName: Optional[str] = None
    parentFolderId: Optional[str] = None
    childFolderCount: Optional[int] = None
    totalItemCount: Optional[int] = None
    unreadItemCount: Optional[int] = None
    sizeInBytes: Optional[int] = None
    isHidden: Optional[bool] = None
    wellKnownName: Optional[str] = None


class Attachment(_Out):
    """Attachment metadata as Graph lists it (contentBytes is stripped by the connector)."""
    id: Optional[str] = None
    name: Optional[str] = None
    contentType: Optional[str] = None
    size: Optional[int] = None
    isInline: Optional[bool] = None
    contentId: Optional[str] = None
    odata_type: Optional[str] = Field(default=None, alias="@odata.type")
    lastModifiedDateTime: Optional[str] = None


class Header(_Out):
    name: str
    value: Optional[str] = None


class Message(_Out):
    """A Graph message as the connector returns it, with its attachment metadata attached."""
    id: str
    subject: Optional[str] = None
    bodyPreview: Optional[str] = None
    body: Optional[Body] = None
    from_: Optional[Recipient] = Field(default=None, alias="from")
    sender: Optional[Recipient] = None
    toRecipients: list[Recipient] = []
    ccRecipients: list[Recipient] = []
    bccRecipients: list[Recipient] = []
    replyTo: list[Recipient] = []
    receivedDateTime: Optional[str] = None
    sentDateTime: Optional[str] = None
    createdDateTime: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None
    parentFolderId: Optional[str] = None
    conversationId: Optional[str] = None
    internetMessageId: Optional[str] = None
    internetMessageHeaders: list[Header] = []
    webLink: Optional[str] = None
    importance: Optional[str] = None
    isRead: Optional[bool] = None
    isDraft: Optional[bool] = None
    hasAttachments: Optional[bool] = None
    categories: list[str] = []
    flag: Optional[Flag] = None
    attachments: list[Attachment] = []
    parsed_attachment_data: list[Any] = []
    email_as_attachment: dict[str, Any] = {}


class AttachmentContent(_Out):
    """Result of get_attachment. A file attachment is written to the FortiSOAR file store
    (cyops_file_path, sha256 of the bytes). An item attachment (message, event, contact) is
    saved as an .eml. A reference attachment (a link to a cloud file) has no content in the
    mailbox, so nothing is saved and sourceUrl says where the file lives."""
    id: Optional[str] = None
    name: Optional[str] = None
    contentType: Optional[str] = None
    size: Optional[int] = None
    odata_type: Optional[str] = Field(default=None, alias="@odata.type")
    attachment_type: Literal["file", "item", "reference", "unknown"]
    saved: bool
    cyops_file_path: Optional[str] = None
    sha256: Optional[str] = None
    sourceUrl: Optional[str] = None
    providerType: Optional[str] = None
    note: str = ""


class MessageEml(_Out):
    """Result of get_message_eml: the message's MIME source stored as a FortiSOAR attachment.
    odata_id (@id) is the attachment IRI; an update_record step links it to an alert."""
    odata_id: str = Field(alias="@id")
    name: str
    size: int
    sha256: str
    message_id: str
    cyops_file_path: str


class InboxRule(_Out):
    """A mailbox (inbox) rule as Graph returns it, plus two flags for BEC triage:
    forwardsOrRedirects (forwardTo, forwardAsAttachmentTo or redirectTo is set) and
    deletesMail (actions.delete is set)."""
    id: str
    displayName: Optional[str] = None
    sequence: Optional[int] = None
    isEnabled: Optional[bool] = None
    hasError: Optional[bool] = None
    isReadOnly: Optional[bool] = None
    conditions: dict[str, Any] = {}
    exceptions: dict[str, Any] = {}
    actions: dict[str, Any] = {}
    forwardsOrRedirects: bool = False
    deletesMail: bool = False


class RuleDeleted(_Out):
    status: str
    message: str
    rule_id: str


class BulkDeleteResult(_Out):
    """delete_messages_bulk: one entry per requested message. A Graph error on one message is
    an Error_List entry, not a failed run, so a partial purge is visible in the result."""
    Message_Deleted_List: list[dict[str, Any]] = []
    Error_List: list[dict[str, Any]] = []
    Total_Requested: int
    Total_Users_Processed: int


class Ack(_Out):
    """Acknowledgement for operations whose Graph response is empty (sendMail, forward,
    reply, delete). The connector returns status and message."""
    status: str
    message: str


class EmailCategories(_Out):
    emai_address: Optional[str] = None
    email_address: Optional[str] = None
    message_id: str
    categories: list[str] = []


class ThreatSubmission(_Out):
    """Graph security emailThreatSubmission (beta endpoint). Live-verified on 1.5.0 after the
    ThreatSubmission.ReadWrite.All grant; the refusal before the grant is kept as an error fixture."""
    id: Optional[str] = None
    category: Optional[str] = None
    createdDateTime: Optional[str] = None
    status: Optional[str] = None


class ApiPassthrough(_Out):
    """execute_api_request returns whatever Graph returned. Shape depends on the endpoint.
    Only the collection envelope is typed; a single object or a list is accepted as-is."""
    value: Optional[list[Any]] = None


# -- input models -------------------------------------------------------------------
# Checked before any network call. Required fields are non-empty; everything else is loose,
# because playbooks pass optional values as empty strings. Extra keys are allowed.

class _In(BaseModel):
    # FortiSOAR's Jinja renders "1" as the integer 1; numeric ids must still validate as str.
    model_config = ConfigDict(extra="allow", populate_by_name=True, coerce_numbers_to_str=True)


def _nonempty(value, field):
    if value is None or (isinstance(value, (str, list, dict)) and not value):
        raise ValueError(f"{field} is required")
    return value


class MailboxIn(_In):
    user_id: str

    @field_validator("user_id")
    @classmethod
    def _u(cls, v):
        return _nonempty(v, "user_id")


class FolderListIn(MailboxIn):
    limit: Any = None
    source_folder: Any = None
    folder_id: Any = None


class ListMessagesIn(MailboxIn):
    source: Any = None
    folder_id: Any = None
    odata_query: Any = None
    search: Any = None
    mark_as_read: Any = None
    mark_read: Any = None
    parse_inline: Any = None
    download_attachments: Any = None
    save_email: Any = None
    limit: Any = None


class MessageIn(MailboxIn):
    message_id: str

    @field_validator("message_id")
    @classmethod
    def _m(cls, v):
        return _nonempty(v, "message_id")


class MoveCopyIn(MessageIn):
    destination_folder: Any = None
    folder_id: Any = None


class DeleteEmailIn(MessageIn):
    source: Any = None
    folder_id: Any = None


class CategoryIn(MessageIn):
    category: Any = None


class SendEmailIn(_In):
    to_recipients: Any

    @field_validator("to_recipients")
    @classmethod
    def _t(cls, v):
        return _nonempty(v, "to_recipients")


class ForwardIn(_In):
    """Forward and reply take the message id and the sending mailbox, not a user_id field."""
    message_id: str
    to_recipients: Any
    from_recipients: Any

    @field_validator("message_id", "to_recipients", "from_recipients")
    @classmethod
    def _r(cls, v, info):
        return _nonempty(v, info.field_name)


class ReplyIn(_In):
    message_id: str
    to: Any
    from_recipients: Any = None

    @field_validator("message_id", "to")
    @classmethod
    def _to(cls, v, info):
        return _nonempty(v, info.field_name)


class ThreatIn(_In):
    input: str

    @field_validator("input")
    @classmethod
    def _i(cls, v):
        return _nonempty(v, "input")


class NoIn(_In):
    """Operations with no required parameters."""


class AttachmentIn(MessageIn):
    attachment_id: str

    @field_validator("attachment_id")
    @classmethod
    def _a(cls, v):
        return _nonempty(v, "attachment_id")


class RuleIn(MailboxIn):
    pass


_PICK_ID = re.compile(r"\[([^\[\]\s]+)\]\s*$")


class DeleteRuleIn(MailboxIn):
    """rule_id is a bare id, or the 'Name [id]' the rule dropdown shows."""
    rule_id: str

    @field_validator("rule_id")
    @classmethod
    def _r(cls, v):
        found = _PICK_ID.search(v or "")
        return _nonempty(found.group(1) if found else v, "rule_id")


class PickerIn(_In):
    """Dropdown sources. The FortiSOAR form passes every sibling field; only user_id is read."""
    user_id: Any = None


class MessageRef(_In):
    user_id: str
    message_id: str

    @field_validator("user_id", "message_id")
    @classmethod
    def _ids(cls, v):
        _nonempty(v, "id")
        if any(ch in v for ch in "/?#\\ "):
            raise ValueError("id must not contain a slash, query or space")
        return v


class DeleteMessagesBulkIn(_In):
    """A list of {user_id, message_id} pairs, or the same list as a JSON string (FortiSOAR form)."""
    user_list: list[MessageRef] = Field(..., min_length=1, max_length=200)

    @field_validator("user_list", mode="before")
    @classmethod
    def _as_list(cls, v):
        if isinstance(v, str):
            import json
            try:
                v = json.loads(v)
            except ValueError as err:
                raise ValueError("user_list must be a JSON list") from err
        return v


class GraphRequestIn(_In):
    endpoint: str
    method: Literal["DELETE", "GET", "PATCH", "POST", "PUT"] = "GET"
    query_params: Any = None
    payload: Any = None

    @field_validator("endpoint")
    @classmethod
    def _e(cls, v):
        return _nonempty(v, "endpoint")


# Per operation: (input model, output model). Output is what the connector returns (and what
# playbook mock_result must match). Input is what validate_input checks before the call.
OPERATION_MODELS: dict[str, tuple[type, Any]] = {
    "get_folders": (FolderListIn, list[Folder]),
    "get_child_folders": (FolderListIn, list[Folder]),
    "get_unread_emails": (ListMessagesIn, list[Message]),
    "search_emails": (ListMessagesIn, list[Message]),
    "get_message": (MessageIn, Message),
    "list_attachments": (MessageIn, list[Attachment]),
    "get_attachment": (AttachmentIn, AttachmentContent),
    "get_message_eml": (MessageIn, MessageEml),
    "list_inbox_rules": (RuleIn, list[InboxRule]),
    "delete_inbox_rule": (DeleteRuleIn, RuleDeleted),
    "move_email": (MoveCopyIn, Message),
    "copy_email": (MoveCopyIn, Message),
    "delete_email": (DeleteEmailIn, Ack),
    "delete_messages_bulk": (DeleteMessagesBulkIn, BulkDeleteResult),
    "list_mailbox_users": (NoIn, list[str]),
    "list_mail_folder_paths": (PickerIn, list[str]),
    "list_inbox_rule_choices": (PickerIn, list[str]),
    "get_email_templates": (NoIn, list[str]),
    "send_email": (SendEmailIn, Ack),
    "forward_email": (ForwardIn, Ack),
    "send_email_as_reply": (ReplyIn, Ack),
    "create_email_threat_submission": (ThreatIn, ThreatSubmission),
    "get_email_categories": (MessageIn, EmailCategories),
    "add_email_category": (CategoryIn, Message),
    "remove_email_category": (CategoryIn, Message),
    "execute_api_request": (GraphRequestIn, ApiPassthrough),
}


def validate(operation: str, data: Any):
    """Validate an output against its operation's output model. Raises pydantic.ValidationError."""
    _, model = OPERATION_MODELS[operation]
    return TypeAdapter(model).validate_python(data)


def validate_input(operation: str, params: dict) -> dict:
    """Validate the parameters of an operation before any network call.
    Raises pydantic.ValidationError (the connector turns it into a ConnectorError)."""
    model, _ = OPERATION_MODELS[operation]
    return model.model_validate(params or {}).model_dump()
