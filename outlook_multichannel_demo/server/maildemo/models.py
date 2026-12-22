from django.db import models


class MailJob(models.Model):
    """One email task, created by the Django app and executed by one channel."""

    CHANNEL_CLIENT = "client"
    CHANNEL_ADDIN = "addin"
    CHANNEL_SERVER = "server"
    CHANNEL_CHOICES = [
        (CHANNEL_CLIENT, "Client machine (Outlook COM via extension)"),
        (CHANNEL_ADDIN, "Outlook add-in (Office.js)"),
        (CHANNEL_SERVER, "Server-side (SMTP/EWS)"),
    ]

    ACTION_CREATE = "create"
    ACTION_SEND = "send"
    ACTION_REPLY = "reply"
    ACTION_CHOICES = [
        (ACTION_CREATE, "Create draft"),
        (ACTION_SEND, "Send"),
        (ACTION_REPLY, "Reply"),
    ]

    STATUS_PENDING = "pending"
    STATUS_DONE = "done"
    STATUS_FAILED = "failed"
    STATUS_CHOICES = [
        (STATUS_PENDING, "Pending"),
        (STATUS_DONE, "Done"),
        (STATUS_FAILED, "Failed"),
    ]

    REPLY_MATCH_MESSAGE_ID = "message_id"
    REPLY_MATCH_SUBJECT = "subject"
    REPLY_MATCH_CHOICES = [
        (REPLY_MATCH_MESSAGE_ID, "Message-ID (In-Reply-To)"),
        (REPLY_MATCH_SUBJECT, "Subject + recency"),
    ]

    SUBJECT_MATCH_ENDSWITH = "endswith"
    SUBJECT_MATCH_STARTSWITH = "startswith"
    SUBJECT_MATCH_CONTAINS = "contains"
    SUBJECT_MATCH_EXACT = "exact"
    SUBJECT_MATCH_CHOICES = [
        (SUBJECT_MATCH_ENDSWITH, "Ends with (default)"),
        (SUBJECT_MATCH_STARTSWITH, "Starts with"),
        (SUBJECT_MATCH_CONTAINS, "Contains"),
        (SUBJECT_MATCH_EXACT, "Exact"),
    ]

    REPLY_MODE_REPLY = "reply"
    REPLY_MODE_REPLY_ALL = "reply_all"
    REPLY_MODE_CHOICES = [
        (REPLY_MODE_REPLY, "Reply"),
        (REPLY_MODE_REPLY_ALL, "Reply all"),
    ]

    RECIPIENT_KEEP = "keep"
    RECIPIENT_REPLACE = "replace"
    RECIPIENT_ADD = "add"
    RECIPIENT_MODE_CHOICES = [
        (RECIPIENT_KEEP, "Keep original recipients"),
        (RECIPIENT_REPLACE, "Replace with To/Cc/Bcc fields"),
        (RECIPIENT_ADD, "Add To/Cc/Bcc fields to original recipients"),
    ]

    REPLY_TARGET_CURRENT = "current"
    REPLY_TARGET_SEARCH = "search"
    REPLY_TARGET_CHOICES = [
        (REPLY_TARGET_CURRENT, "Currently selected/open mail in Outlook"),
        (REPLY_TARGET_SEARCH, "Search mailbox (Message-ID / subject + recency)"),
    ]

    channel = models.CharField(max_length=16, choices=CHANNEL_CHOICES)
    action = models.CharField(max_length=16, choices=ACTION_CHOICES, default=ACTION_CREATE)
    to = models.TextField(blank=True)
    cc = models.TextField(blank=True)
    bcc = models.TextField(blank=True)
    subject = models.CharField(max_length=500, blank=True)
    body = models.TextField(blank=True)
    body_is_html = models.BooleanField(
        default=False,
        help_text="Treat the body as HTML (tables, formatting, inline images).",
    )
    in_reply_to = models.CharField(
        max_length=500,
        blank=True,
        help_text="Internet Message-ID of the message being replied to (server channel).",
    )
    reply_match = models.CharField(
        max_length=16,
        choices=REPLY_MATCH_CHOICES,
        default=REPLY_MATCH_MESSAGE_ID,
        help_text="How to locate the original message for a reply.",
    )
    reply_within_days = models.PositiveIntegerField(
        default=7,
        help_text="Only consider original messages received within this many days.",
    )
    reply_mode = models.CharField(max_length=16, choices=REPLY_MODE_CHOICES, default=REPLY_MODE_REPLY)
    recipient_mode = models.CharField(
        max_length=16, choices=RECIPIENT_MODE_CHOICES, default=RECIPIENT_KEEP
    )
    reply_target = models.CharField(
        max_length=16, choices=REPLY_TARGET_CHOICES, default=REPLY_TARGET_CURRENT
    )
    subject_match = models.CharField(
        max_length=16,
        choices=SUBJECT_MATCH_CHOICES,
        default=SUBJECT_MATCH_ENDSWITH,
        help_text="How the subject is compared for reply search (after RE:/FW: stripping).",
    )
    status = models.CharField(max_length=16, choices=STATUS_CHOICES, default=STATUS_PENDING)
    error = models.TextField(blank=True)
    detail = models.TextField(blank=True, help_text="Transport info or client response.")
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self) -> str:
        return f"#{self.pk} [{self.channel}/{self.action}] {self.subject or '(no subject)'}"

    def payload(self, request=None) -> dict:
        """The JSON the client-side channels receive."""
        attachments = []
        for att in self.attachments.all():
            url = None
            if request is not None:
                url = request.build_absolute_uri(f"/api/jobs/{self.pk}/attachments/{att.pk}/")
            attachments.append({"name": att.original_name, "size": att.file.size, "url": url})
        inline_images = []
        for img in self.inline_images.all():
            url = None
            if request is not None:
                url = request.build_absolute_uri(f"/api/jobs/{self.pk}/inline-images/{img.pk}/")
            inline_images.append(
                {
                    "content_id": img.content_id,
                    "name": img.original_name,
                    "content_type": img.content_type,
                    "url": url,
                }
            )
        return {
            "job_id": self.pk,
            "action": self.action,
            "to": self.to,
            "cc": self.cc,
            "bcc": self.bcc,
            "subject": self.subject,
            "body": self.body,
            "html": self.body_is_html,
            "inline_images": inline_images,
            "in_reply_to": self.in_reply_to,
            "reply_match": self.reply_match,
            "subject_match": self.subject_match,
            "reply_within_days": self.reply_within_days,
            "reply_mode": self.reply_mode,
            "recipient_mode": self.recipient_mode,
            "reply_target": self.reply_target,
            "attachments": attachments,
        }


class MailAttachment(models.Model):
    job = models.ForeignKey(MailJob, related_name="attachments", on_delete=models.CASCADE)
    file = models.FileField(upload_to="attachments/%Y/%m/%d/")
    original_name = models.CharField(max_length=255)

    def __str__(self) -> str:
        return self.original_name


class MailInlineImage(models.Model):
    """An image referenced as cid:<content_id> inside an HTML body."""

    job = models.ForeignKey(MailJob, related_name="inline_images", on_delete=models.CASCADE)
    file = models.FileField(upload_to="inline_images/%Y/%m/%d/")
    original_name = models.CharField(max_length=255)
    content_id = models.CharField(max_length=255)
    content_type = models.CharField(max_length=100, blank=True)

    def __str__(self) -> str:
        return f"{self.original_name} ({self.content_id})"


class MailOAuthToken(models.Model):
    """Encrypted refresh token for the server channel, per mailbox + protocol flow."""

    FLOW_CHOICES = [("smtp", "SMTP"), ("imap", "IMAP"), ("ews", "EWS")]

    email = models.EmailField()
    flow = models.CharField(max_length=16, choices=FLOW_CHOICES)
    refresh_token_enc = models.TextField()
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        unique_together = [("email", "flow")]

    def __str__(self) -> str:
        return f"{self.email} [{self.flow}]"
