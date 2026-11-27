"""Pydantic models for every operation's output.

Used by tests (fixtures captured from the live tenant must validate) and by
playbook mock_result checks. The connector itself returns plain dicts; these
models are the contract. Extra keys are allowed so a Graph field added later
does not break a playbook. Where a live capture was refused by the tenant
(see fixtures/live and the README), the model is typed from the Graph
reference and the test asserts the captured error instead.
"""
from __future__ import annotations

from typing import Any, Optional

from pydantic import BaseModel, ConfigDict, Field, TypeAdapter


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
    id: Optional[str] = None
    name: Optional[str] = None
    contentType: Optional[str] = None
    size: Optional[int] = None
    isInline: Optional[bool] = None
    contentId: Optional[str] = None


class Message(_Out):
    """A Graph message as the connector returns it, with its attachments attached."""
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
    """Graph security emailThreatSubmission. Not live-verified: the connector app lacks
    ThreatSubmission permission on the trial tenant (captured as an error)."""
    id: Optional[str] = None
    category: Optional[str] = None
    createdDateTime: Optional[str] = None
    status: Optional[str] = None


class ApiPassthrough(_Out):
    """execute_api_request returns whatever Graph returned. Shape depends on the endpoint.
    The live probe was refused (mailbox rules need MailboxSettings permission), so only the
    collection envelope is typed here."""
    value: Optional[list[Any]] = None


# Output type per operation. Pydantic models for objects, TypeAdapter-able types for lists.
OPERATION_MODELS: dict[str, Any] = {
    "get_folders": list[Folder],
    "get_child_folders": list[Folder],
    "get_unread_emails": list[Message],
    "search_emails": list[Message],
    "move_email": Message,
    "copy_email": Message,
    "delete_email": Ack,
    "get_email_templates": list[str],
    "send_email": Ack,
    "forward_email": Ack,
    "send_email_as_reply": Ack,
    "create_email_threat_submission": ThreatSubmission,
    "get_email_categories": EmailCategories,
    "add_email_category": Message,
    "remove_email_category": Message,
    "execute_api_request": ApiPassthrough,
}


def validate(operation: str, data: Any):
    """Validate an output against its operation's model. Raises pydantic.ValidationError."""
    model = OPERATION_MODELS[operation]
    return TypeAdapter(model).validate_python(data)
