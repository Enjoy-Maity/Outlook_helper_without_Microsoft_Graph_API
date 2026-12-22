"""Django ORM implementation of the MailStore/TokenStore protocols."""
from __future__ import annotations

from django.core.files.base import ContentFile
from django.db import transaction

from ...models import (
    AttachmentSummary,
    InlineImageSummary,
    LoadedAttachment,
    LoadedInlineImage,
    LoadedJob,
    MailJob,
    StoredFile,
    TokenRecord,
)
from .models import OutlookAttachment, OutlookInlineImage, OutlookJob, OutlookOAuthToken


def _to_dataclass(obj: OutlookJob) -> MailJob:
    return MailJob(
        id=obj.pk,
        channel=obj.channel,
        action=obj.action,
        to=obj.to,
        cc=obj.cc,
        bcc=obj.bcc,
        subject=obj.subject,
        body=obj.body,
        body_is_html=obj.body_is_html,
        in_reply_to=obj.in_reply_to,
        reply_match=obj.reply_match,
        reply_within_days=obj.reply_within_days,
        reply_mode=obj.reply_mode,
        recipient_mode=obj.recipient_mode,
        reply_target=obj.reply_target,
        subject_match=obj.subject_match,
        status=obj.status,
        error=obj.error,
        detail=obj.detail,
        created_at=obj.created_at,
        updated_at=obj.updated_at,
    )


def _read_field(field) -> bytes:
    with field.open("rb") as fh:
        return fh.read()


class DjangoMailStore:
    """Store jobs/files/tokens in the integration app's Django models."""

    def create_job(self, job: MailJob, attachments, inline_images) -> MailJob:
        with transaction.atomic():
            obj = OutlookJob.objects.create(
                channel=job.channel,
                action=job.action,
                to=job.to,
                cc=job.cc,
                bcc=job.bcc,
                subject=job.subject,
                body=job.body,
                body_is_html=job.body_is_html,
                in_reply_to=job.in_reply_to,
                reply_match=job.reply_match,
                reply_within_days=job.reply_within_days,
                reply_mode=job.reply_mode,
                recipient_mode=job.recipient_mode,
                reply_target=job.reply_target,
                subject_match=job.subject_match,
                status=job.status or "pending",
                error="",
                detail="",
            )
            for filename, content_type, data in attachments:
                att = OutlookAttachment(
                    job=obj,
                    original_name=filename,
                    content_type=content_type,
                    size=len(data),
                )
                att.file.save(filename, ContentFile(data), save=True)
            for content_id, filename, content_type, data in inline_images:
                img = OutlookInlineImage(
                    job=obj,
                    original_name=filename,
                    content_id=content_id,
                    content_type=content_type,
                    size=len(data),
                )
                img.file.save(filename, ContentFile(data), save=True)
        return _to_dataclass(obj)

    def get_job(self, job_id: int) -> MailJob | None:
        obj = OutlookJob.objects.filter(pk=job_id).first()
        return _to_dataclass(obj) if obj else None

    def list_jobs(self, limit: int = 10, channel: str | None = None) -> list[MailJob]:
        qs = OutlookJob.objects.all()
        if channel:
            qs = qs.filter(channel=channel)
        return [_to_dataclass(obj) for obj in qs.order_by("-id")[: max(0, int(limit))]]

    def update_job(self, job_id, *, status=None, error=None, detail=None) -> MailJob | None:
        obj = OutlookJob.objects.filter(pk=job_id).first()
        if obj is None:
            return None
        fields = ["updated_at"]
        if status is not None:
            obj.status = status
            fields.append("status")
        if error is not None:
            obj.error = error
            fields.append("error")
        if detail is not None:
            obj.detail = detail
            fields.append("detail")
        obj.save(update_fields=fields)
        return _to_dataclass(obj)

    def list_attachments(self, job_id: int) -> list[AttachmentSummary]:
        return [
            AttachmentSummary(
                id=att.pk,
                filename=att.original_name,
                content_type=att.content_type,
                size=att.size,
            )
            for att in OutlookAttachment.objects.filter(job_id=job_id).order_by("id")
        ]

    def list_inline_images(self, job_id: int) -> list[InlineImageSummary]:
        return [
            InlineImageSummary(
                id=img.pk,
                content_id=img.content_id,
                filename=img.original_name,
                content_type=img.content_type,
                size=img.size,
            )
            for img in OutlookInlineImage.objects.filter(job_id=job_id).order_by("id")
        ]

    def get_attachment(self, job_id: int, attachment_id: int) -> StoredFile | None:
        att = OutlookAttachment.objects.filter(pk=attachment_id, job_id=job_id).first()
        if att is None:
            return None
        return StoredFile(
            id=att.pk,
            filename=att.original_name,
            content_type=att.content_type,
            data=_read_field(att.file),
        )

    def get_inline_image(self, job_id: int, image_id: int) -> StoredFile | None:
        img = OutlookInlineImage.objects.filter(pk=image_id, job_id=job_id).first()
        if img is None:
            return None
        return StoredFile(
            id=img.pk,
            filename=img.original_name,
            content_type=img.content_type,
            data=_read_field(img.file),
            content_id=img.content_id,
        )

    def load_job(self, job_id: int) -> LoadedJob | None:
        job = self.get_job(job_id)
        if job is None:
            return None
        attachments = [
            LoadedAttachment(att.original_name, att.content_type, _read_field(att.file))
            for att in OutlookAttachment.objects.filter(job_id=job_id).order_by("id")
        ]
        inline_images = [
            LoadedInlineImage(
                img.content_id, img.original_name, img.content_type, _read_field(img.file)
            )
            for img in OutlookInlineImage.objects.filter(job_id=job_id).order_by("id")
        ]
        return LoadedJob(job=job, attachments=attachments, inline_images=inline_images)

    # --- OAuth tokens ---------------------------------------------------------
    def save_token(self, email: str, flow: str, refresh_token_enc: str) -> None:
        OutlookOAuthToken.objects.update_or_create(
            email=email, flow=flow, defaults={"refresh_token_enc": refresh_token_enc}
        )

    def get_token(self, email: str, flow: str) -> str | None:
        obj = OutlookOAuthToken.objects.filter(email=email, flow=flow).first()
        return obj.refresh_token_enc if obj else None

    def list_tokens(self) -> list[TokenRecord]:
        return [
            TokenRecord(email=obj.email, flow=obj.flow, updated_at=obj.updated_at)
            for obj in OutlookOAuthToken.objects.order_by("email", "flow")
        ]


__all__ = ["DjangoMailStore"]
