from django.db import models


class OutlookJob(models.Model):
    channel = models.CharField(max_length=16)
    action = models.CharField(max_length=16, default="create")
    to = models.TextField(blank=True)
    cc = models.TextField(blank=True)
    bcc = models.TextField(blank=True)
    subject = models.CharField(max_length=500, blank=True)
    body = models.TextField(blank=True)
    body_is_html = models.BooleanField(default=False)
    in_reply_to = models.CharField(max_length=500, blank=True)
    reply_match = models.CharField(max_length=16, default="message_id")
    reply_within_days = models.PositiveIntegerField(default=7)
    reply_mode = models.CharField(max_length=16, default="reply")
    recipient_mode = models.CharField(max_length=16, default="keep")
    reply_target = models.CharField(max_length=16, default="current")
    subject_match = models.CharField(max_length=16, default="endswith")
    status = models.CharField(max_length=16, default="pending")
    error = models.TextField(blank=True)
    detail = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = "outlook_jobs"
        ordering = ["-id"]

    def __str__(self) -> str:
        return f"#{self.pk} [{self.channel}/{self.action}] {self.subject or '(no subject)'}"


class OutlookAttachment(models.Model):
    job = models.ForeignKey(OutlookJob, related_name="attachments", on_delete=models.CASCADE)
    file = models.FileField(upload_to="outlook/attachments/%Y/%m/%d/")
    original_name = models.CharField(max_length=255)
    content_type = models.CharField(max_length=100, blank=True)
    size = models.PositiveBigIntegerField(default=0)

    class Meta:
        db_table = "outlook_attachments"

    def __str__(self) -> str:
        return self.original_name


class OutlookInlineImage(models.Model):
    job = models.ForeignKey(OutlookJob, related_name="inline_images", on_delete=models.CASCADE)
    file = models.FileField(upload_to="outlook/inline_images/%Y/%m/%d/")
    original_name = models.CharField(max_length=255)
    content_id = models.CharField(max_length=255)
    content_type = models.CharField(max_length=100, blank=True)
    size = models.PositiveBigIntegerField(default=0)

    class Meta:
        db_table = "outlook_inline_images"

    def __str__(self) -> str:
        return f"{self.original_name} ({self.content_id})"


class OutlookOAuthToken(models.Model):
    email = models.EmailField()
    flow = models.CharField(max_length=16)
    refresh_token_enc = models.TextField()
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = "outlook_oauth_tokens"
        unique_together = [("email", "flow")]

    def __str__(self) -> str:
        return f"{self.email} [{self.flow}]"
