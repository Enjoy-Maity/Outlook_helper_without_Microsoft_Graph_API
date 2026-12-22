"""Framework-neutral orchestration service for the mail job API."""
from __future__ import annotations

import json
import logging
import mimetypes
import os
from typing import Any, Callable, Mapping, Sequence

from .config import OAuthConfig, ServerChannelConfig
from .html_utils import (
    clean_content_id,
    extract_data_uri_images,
    new_content_id,
    truthy,
)
from .mailers import MailerError, send_server_side as _send_server_side
from .models import (
    ACTIONS,
    CHANNELS,
    DEFAULT_INLINE_IMAGE_BYTES,
    DEFAULT_MAX_INLINE_IMAGES,
    REPLY_MATCHES,
    REPLY_MODES,
    REPLY_TARGETS,
    RECIPIENT_MODES,
    SUBJECT_MATCHES,
    JobCreateInput,
    MailJob,
    StoredFile,
    TokenRecord,
    UploadedFile,
)
from .oauth import OAuthError, OAuthManager, OAuthNotConfigured, SCOPES
from .storage import InMemoryTokenStore, MailStore, TokenStore

logger = logging.getLogger(__name__)

DEFAULT_URL_PREFIX = "/api/outlook"

# url_builder(job_id, kind, file_id) -> URL; kind is "attachment" or "inline_image".
UrlBuilder = Callable[[int, str, int], str]


class OutlookError(Exception):
    """Base error for the generic mail service."""


class ValidationError(OutlookError):
    """Invalid client input (maps to HTTP 400 in adapters)."""


class NotFoundError(OutlookError):
    """Missing job/file (maps to HTTP 404 in adapters)."""


def _normalize_prefix(prefix: str) -> str:
    prefix = "/" + (prefix or "").strip("/")
    return "" if prefix == "/" else prefix


def _parse_reply_days(value: Any) -> int:
    try:
        days = int(str(value).strip())
    except (TypeError, ValueError):
        return 7
    return max(1, days)


def _field(form: Mapping[str, Any], key: str, default: str = "") -> str:
    value = form.get(key, default)
    return default if value is None else str(value)


def job_input_from_mapping(
    form: Mapping[str, Any],
    *,
    attachments: Sequence[UploadedFile] = (),
    inline_images: Sequence[UploadedFile] = (),
    inline_image_cids: Sequence[str] = (),
) -> JobCreateInput:
    """Build a :class:`JobCreateInput` from a framework-neutral form mapping."""
    return JobCreateInput(
        channel=_field(form, "channel", "client").strip() or "client",
        action=_field(form, "action", "create").strip() or "create",
        to=_field(form, "to").strip(),
        cc=_field(form, "cc").strip(),
        bcc=_field(form, "bcc").strip(),
        subject=_field(form, "subject").strip(),
        body=_field(form, "body", ""),
        body_is_html=truthy(form.get("body_is_html")),
        html=truthy(form.get("html")),
        in_reply_to=_field(form, "in_reply_to").strip(),
        reply_match=_field(form, "reply_match", "message_id").strip() or "message_id",
        subject_match=_field(form, "subject_match", "endswith").strip() or "endswith",
        reply_within_days=_parse_reply_days(form.get("reply_within_days", 7)),
        reply_mode=_field(form, "reply_mode", "reply").strip() or "reply",
        recipient_mode=_field(form, "recipient_mode", "keep").strip() or "keep",
        reply_target=_field(form, "reply_target", "current").strip() or "current",
        attachments=list(attachments),
        inline_images=list(inline_images),
        inline_image_cids=[str(c or "") for c in inline_image_cids],
    )


def _safe_filename(name: str, fallback: str) -> str:
    base = os.path.basename((name or "").replace("\\", "/")).strip()
    return base or fallback


class MailService:
    """Reusable business logic behind every framework adapter.

    ``store`` must implement :class:`outlook_multichannel.storage.MailStore`.
    If it also implements ``TokenStore`` it is used for OAuth tokens; otherwise
    pass ``token_store`` (an in-memory token store is used as a last resort).
    """

    def __init__(
        self,
        store: MailStore,
        *,
        token_store: TokenStore | None = None,
        server_config: ServerChannelConfig | None = None,
        oauth_config: OAuthConfig | None = None,
        url_prefix: str = DEFAULT_URL_PREFIX,
        max_inline_images: int = DEFAULT_MAX_INLINE_IMAGES,
        max_inline_image_bytes: int = DEFAULT_INLINE_IMAGE_BYTES,
    ) -> None:
        self.store = store
        if token_store is None:
            token_store = store if isinstance(store, TokenStore) else InMemoryTokenStore()
        self.token_store = token_store
        self.server_config = server_config or ServerChannelConfig.from_env()
        self.oauth_config = oauth_config or OAuthConfig.from_env()
        self.oauth = OAuthManager(self.oauth_config, self.token_store)
        self.url_prefix = _normalize_prefix(url_prefix)
        self.max_inline_images = max_inline_images
        self.max_inline_image_bytes = max_inline_image_bytes

    # --- job creation ---------------------------------------------------------
    def create_job(self, data: JobCreateInput) -> MailJob:
        channel = (data.channel or "").strip()
        if channel not in CHANNELS:
            raise ValidationError(f"Unknown channel: {channel}")
        action = (data.action or "").strip()
        if action not in ACTIONS:
            raise ValidationError(f"Unknown action: {action}")

        reply_match = data.reply_match if data.reply_match in REPLY_MATCHES else "message_id"
        subject_match = data.subject_match if data.subject_match in SUBJECT_MATCHES else "endswith"
        reply_mode = data.reply_mode if data.reply_mode in REPLY_MODES else "reply"
        recipient_mode = data.recipient_mode if data.recipient_mode in RECIPIENT_MODES else "keep"
        reply_target = data.reply_target if data.reply_target in REPLY_TARGETS else "current"

        body = data.body or ""
        body_is_html = bool(data.body_is_html or data.html)
        extracted_inline: list[dict[str, Any]] = []
        if body_is_html:
            body, extracted_inline = extract_data_uri_images(
                body,
                max_images=self.max_inline_images,
                max_image_bytes=self.max_inline_image_bytes,
            )

        uploaded_inline = list(data.inline_images)
        if uploaded_inline or extracted_inline:
            body_is_html = True

        attachments: list[tuple[str, str, bytes]] = []
        for index, item in enumerate(data.attachments):
            filename = _safe_filename(item.filename, f"attachment-{index + 1}")
            content_type = (
                (item.content_type or "").split(";", 1)[0].strip()
                or mimetypes.guess_type(filename)[0]
                or "application/octet-stream"
            )
            attachments.append((filename, content_type, bytes(item.data or b"")))

        inline_images: list[tuple[str, str, str, bytes]] = []
        cids = list(data.inline_image_cids)
        for index, item in enumerate(uploaded_inline):
            content_id = clean_content_id(cids[index] if index < len(cids) else "") or new_content_id()
            filename = _safe_filename(item.filename, f"inline-{index + 1}")
            content_type = (
                (item.content_type or "").split(";", 1)[0].strip()
                or mimetypes.guess_type(filename)[0]
                or "application/octet-stream"
            )
            inline_images.append((content_id, filename, content_type, bytes(item.data or b"")))
        for item in extracted_inline:
            inline_images.append(
                (
                    item["content_id"],
                    item["filename"],
                    item["content_type"],
                    item["data"],
                )
            )

        job = MailJob(
            channel=channel,
            action=action,
            to=(data.to or "").strip(),
            cc=(data.cc or "").strip(),
            bcc=(data.bcc or "").strip(),
            subject=(data.subject or "").strip(),
            body=body,
            body_is_html=body_is_html,
            in_reply_to=(data.in_reply_to or "").strip(),
            reply_match=reply_match,
            reply_within_days=max(1, int(data.reply_within_days or 7)),
            reply_mode=reply_mode,
            recipient_mode=recipient_mode,
            reply_target=reply_target,
            subject_match=subject_match,
            status="pending",
        )
        return self.store.create_job(job, attachments, inline_images)

    # --- queries / payload ----------------------------------------------------
    def get_job(self, job_id: int) -> MailJob:
        job = self.store.get_job(int(job_id))
        if job is None:
            raise NotFoundError(f"Job {job_id} not found")
        return job

    def list_jobs(self, limit: int = 10, channel: str | None = None) -> list[MailJob]:
        return self.store.list_jobs(limit=limit, channel=channel)

    def jobs_summary(self, limit: int = 10, channel: str | None = None) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for job in self.list_jobs(limit=limit, channel=channel):
            out.append(
                {
                    "id": job.id,
                    "channel": job.channel,
                    "action": job.action,
                    "subject": job.subject,
                    "to": job.to,
                    "status": job.status,
                    "error": job.error,
                    "detail": job.detail,
                    "html": job.body_is_html,
                    "created_at": job.created_at.isoformat() if job.created_at else None,
                    "updated_at": job.updated_at.isoformat() if job.updated_at else None,
                }
            )
        return out

    def addin_jobs(self, limit: int = 20) -> list[dict[str, Any]]:
        jobs = self.store.list_jobs(limit=limit, channel="addin")
        return [
            {
                "id": j.id,
                "subject": j.subject,
                "to": j.to,
                "action": j.action,
                "status": j.status,
                "html": j.body_is_html,
            }
            for j in jobs
        ]

    def default_file_url(self, job_id: int, kind: str, file_id: int) -> str:
        if kind == "attachment":
            return f"{self.url_prefix}/jobs/{job_id}/attachments/{file_id}/"
        return f"{self.url_prefix}/jobs/{job_id}/inline-images/{file_id}/"

    def job_payload(self, job_id: int, url_builder: UrlBuilder | None = None) -> dict[str, Any]:
        job = self.get_job(job_id)
        build_url = url_builder or self.default_file_url

        attachments = []
        for att in self.store.list_attachments(job.id):
            attachments.append(
                {
                    "name": att.filename,
                    "size": att.size,
                    "url": build_url(job.id, "attachment", att.id),
                }
            )
        inline_images = []
        for img in self.store.list_inline_images(job.id):
            inline_images.append(
                {
                    "content_id": img.content_id,
                    "name": img.filename,
                    "content_type": img.content_type,
                    "url": build_url(job.id, "inline_image", img.id),
                }
            )
        return {
            "job_id": job.id,
            "action": job.action,
            "to": job.to,
            "cc": job.cc,
            "bcc": job.bcc,
            "subject": job.subject,
            "body": job.body,
            "html": job.body_is_html,
            "inline_images": inline_images,
            "in_reply_to": job.in_reply_to,
            "reply_match": job.reply_match,
            "subject_match": job.subject_match,
            "reply_within_days": job.reply_within_days,
            "reply_mode": job.reply_mode,
            "recipient_mode": job.recipient_mode,
            "reply_target": job.reply_target,
            "attachments": attachments,
        }

    # --- job state ------------------------------------------------------------
    def record_result(
        self,
        job_id: int,
        ok: bool,
        response: Any = None,
        error: Any = None,
    ) -> MailJob:
        self.get_job(job_id)
        detail = json.dumps(response if response is not None else {}, default=str)[:2000] if ok else ""
        err = "" if ok else str(error or "unknown error")[:2000]
        updated = self.store.update_job(
            int(job_id),
            status="done" if ok else "failed",
            detail=detail,
            error=err,
        )
        if updated is None:
            raise NotFoundError(f"Job {job_id} not found")
        return updated

    def send_server_side(self, job_id: int) -> str:
        """Execute the job through the server-side channel and record the outcome."""
        loaded = self.store.load_job(int(job_id))
        if loaded is None:
            raise NotFoundError(f"Job {job_id} not found")
        try:
            info = _send_server_side(
                loaded,
                self.server_config,
                token_provider=self.oauth.access_token_or_empty,
            )
        except Exception as exc:  # noqa: BLE001 - record every transport failure
            message = str(exc) or exc.__class__.__name__
            self.store.update_job(int(job_id), status="failed", error=message[:2000], detail="")
            if isinstance(exc, MailerError):
                raise
            raise MailerError(message) from exc
        self.store.update_job(int(job_id), status="done", detail=info, error="")
        return info

    # --- files ----------------------------------------------------------------
    def get_attachment(self, job_id: int, attachment_id: int) -> StoredFile:
        stored = self.store.get_attachment(int(job_id), int(attachment_id))
        if stored is None:
            raise NotFoundError(f"Attachment {attachment_id} not found for job {job_id}")
        return stored

    def get_inline_image(self, job_id: int, image_id: int) -> StoredFile:
        stored = self.store.get_inline_image(int(job_id), int(image_id))
        if stored is None:
            raise NotFoundError(f"Inline image {image_id} not found for job {job_id}")
        return stored

    # --- OAuth ----------------------------------------------------------------
    def _check_flow(self, flow: str) -> None:
        if flow not in SCOPES:
            raise NotFoundError(f"Unknown OAuth flow: {flow}")

    def build_oauth_url(self, flow: str, redirect_uri: str, state: str | None = None) -> str:
        self._check_flow(flow)
        return self.oauth.build_auth_url(redirect_uri, flow, state=state if state is not None else flow)

    def complete_oauth(self, code: str, redirect_uri: str, flow: str) -> str:
        self._check_flow(flow)
        return self.oauth.complete_authorization(code, redirect_uri, flow)

    def oauth_tokens(self) -> list[TokenRecord]:
        return self.oauth.connected_tokens()

    def get_access_token(self, email: str, flow: str) -> str:
        return self.oauth.get_access_token(email, flow)


__all__ = [
    "DEFAULT_URL_PREFIX",
    "MailerError",
    "MailService",
    "NotFoundError",
    "OAuthError",
    "OAuthNotConfigured",
    "OutlookError",
    "UrlBuilder",
    "ValidationError",
    "job_input_from_mapping",
    "new_content_id",
]
