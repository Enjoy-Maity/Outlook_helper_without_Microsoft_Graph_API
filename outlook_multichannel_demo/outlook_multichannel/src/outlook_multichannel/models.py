"""Framework-neutral data types and constants for the mail job workflow."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

# --- channels ----------------------------------------------------------------
CHANNEL_CLIENT = "client"
CHANNEL_ADDIN = "addin"
CHANNEL_SERVER = "server"
CHANNELS = (CHANNEL_CLIENT, CHANNEL_ADDIN, CHANNEL_SERVER)
CHANNEL_CHOICES = (
    (CHANNEL_CLIENT, "Client machine (Outlook COM via extension/helper)"),
    (CHANNEL_ADDIN, "Outlook add-in (Office.js)"),
    (CHANNEL_SERVER, "Server-side (SMTP/EWS/dry-run)"),
)

# --- actions -----------------------------------------------------------------
ACTION_CREATE = "create"
ACTION_SEND = "send"
ACTION_REPLY = "reply"
ACTIONS = (ACTION_CREATE, ACTION_SEND, ACTION_REPLY)
ACTION_CHOICES = (
    (ACTION_CREATE, "Create draft"),
    (ACTION_SEND, "Send"),
    (ACTION_REPLY, "Reply"),
)

# --- statuses ----------------------------------------------------------------
STATUS_PENDING = "pending"
STATUS_DONE = "done"
STATUS_FAILED = "failed"
STATUSES = (STATUS_PENDING, STATUS_DONE, STATUS_FAILED)
STATUS_CHOICES = (
    (STATUS_PENDING, "Pending"),
    (STATUS_DONE, "Done"),
    (STATUS_FAILED, "Failed"),
)

# --- reply / recipient options ----------------------------------------------
REPLY_MATCH_MESSAGE_ID = "message_id"
REPLY_MATCH_SUBJECT = "subject"
REPLY_MATCHES = (REPLY_MATCH_MESSAGE_ID, REPLY_MATCH_SUBJECT)
REPLY_MATCH_CHOICES = (
    (REPLY_MATCH_MESSAGE_ID, "Message-ID (In-Reply-To)"),
    (REPLY_MATCH_SUBJECT, "Subject + recency"),
)

SUBJECT_MATCH_ENDSWITH = "endswith"
SUBJECT_MATCH_STARTSWITH = "startswith"
SUBJECT_MATCH_CONTAINS = "contains"
SUBJECT_MATCH_EXACT = "exact"
SUBJECT_MATCHES = (
    SUBJECT_MATCH_ENDSWITH,
    SUBJECT_MATCH_STARTSWITH,
    SUBJECT_MATCH_CONTAINS,
    SUBJECT_MATCH_EXACT,
)
SUBJECT_MATCH_CHOICES = (
    (SUBJECT_MATCH_ENDSWITH, "Ends with (default)"),
    (SUBJECT_MATCH_STARTSWITH, "Starts with"),
    (SUBJECT_MATCH_CONTAINS, "Contains"),
    (SUBJECT_MATCH_EXACT, "Exact"),
)

REPLY_MODE_REPLY = "reply"
REPLY_MODE_REPLY_ALL = "reply_all"
REPLY_MODES = (REPLY_MODE_REPLY, REPLY_MODE_REPLY_ALL)
REPLY_MODE_CHOICES = (
    (REPLY_MODE_REPLY, "Reply"),
    (REPLY_MODE_REPLY_ALL, "Reply all"),
)

RECIPIENT_KEEP = "keep"
RECIPIENT_REPLACE = "replace"
RECIPIENT_ADD = "add"
RECIPIENT_MODES = (RECIPIENT_KEEP, RECIPIENT_REPLACE, RECIPIENT_ADD)
RECIPIENT_MODE_CHOICES = (
    (RECIPIENT_KEEP, "Keep original recipients"),
    (RECIPIENT_REPLACE, "Replace with To/Cc/Bcc fields"),
    (RECIPIENT_ADD, "Add To/Cc/Bcc fields to original recipients"),
)

REPLY_TARGET_CURRENT = "current"
REPLY_TARGET_SEARCH = "search"
REPLY_TARGETS = (REPLY_TARGET_CURRENT, REPLY_TARGET_SEARCH)
REPLY_TARGET_CHOICES = (
    (REPLY_TARGET_CURRENT, "Currently selected/open mail in Outlook"),
    (REPLY_TARGET_SEARCH, "Search mailbox (Message-ID / subject + recency)"),
)

DEFAULT_INLINE_IMAGE_BYTES = 8 * 1024 * 1024
DEFAULT_MAX_INLINE_IMAGES = 20


@dataclass
class MailJob:
    """One email task, created by a web application and executed by one channel."""

    id: int | None = None
    channel: str = CHANNEL_CLIENT
    action: str = ACTION_CREATE
    to: str = ""
    cc: str = ""
    bcc: str = ""
    subject: str = ""
    body: str = ""
    body_is_html: bool = False
    in_reply_to: str = ""
    reply_match: str = REPLY_MATCH_MESSAGE_ID
    reply_within_days: int = 7
    reply_mode: str = REPLY_MODE_REPLY
    recipient_mode: str = RECIPIENT_KEEP
    reply_target: str = REPLY_TARGET_CURRENT
    subject_match: str = SUBJECT_MATCH_ENDSWITH
    status: str = STATUS_PENDING
    error: str = ""
    detail: str = ""
    created_at: datetime | None = None
    updated_at: datetime | None = None


@dataclass
class UploadedFile:
    """A file received from an HTTP multipart request."""

    filename: str
    content_type: str = ""
    data: bytes = b""


@dataclass
class JobCreateInput:
    """Framework-neutral description of a POST /jobs request."""

    channel: str = CHANNEL_CLIENT
    action: str = ACTION_CREATE
    to: str = ""
    cc: str = ""
    bcc: str = ""
    subject: str = ""
    body: str = ""
    body_is_html: bool = False
    html: bool = False
    in_reply_to: str = ""
    reply_match: str = REPLY_MATCH_MESSAGE_ID
    subject_match: str = SUBJECT_MATCH_ENDSWITH
    reply_within_days: int = 7
    reply_mode: str = REPLY_MODE_REPLY
    recipient_mode: str = RECIPIENT_KEEP
    reply_target: str = REPLY_TARGET_CURRENT
    attachments: list[UploadedFile] = field(default_factory=list)
    inline_images: list[UploadedFile] = field(default_factory=list)
    inline_image_cids: list[str] = field(default_factory=list)


@dataclass
class AttachmentSummary:
    """Public metadata for a stored attachment."""

    id: int
    filename: str
    content_type: str
    size: int


@dataclass
class InlineImageSummary:
    """Public metadata for a stored inline (CID) image."""

    id: int
    content_id: str
    filename: str
    content_type: str
    size: int


@dataclass
class StoredFile:
    """A stored file including its bytes."""

    id: int
    filename: str
    content_type: str
    data: bytes
    content_id: str = ""


@dataclass
class LoadedAttachment:
    filename: str
    content_type: str
    data: bytes


@dataclass
class LoadedInlineImage:
    content_id: str
    filename: str
    content_type: str
    data: bytes


@dataclass
class LoadedJob:
    """A job bundled with all its files, ready for server-side sending."""

    job: MailJob
    attachments: list[LoadedAttachment] = field(default_factory=list)
    inline_images: list[LoadedInlineImage] = field(default_factory=list)


@dataclass
class TokenRecord:
    """Metadata about a connected OAuth mailbox token."""

    email: str
    flow: str
    updated_at: datetime | None = None


# Backwards-friendly alias names used by integrations/tests.
AttachmentRef = AttachmentSummary
InlineImageRef = InlineImageSummary


def as_dict(obj: Any) -> dict:
    """Return a plain dict for a dataclass instance."""
    from dataclasses import asdict

    return asdict(obj)
