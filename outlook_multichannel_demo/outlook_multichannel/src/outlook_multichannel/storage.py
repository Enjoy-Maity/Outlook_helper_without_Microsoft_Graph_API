"""Storage contracts and zero-dependency implementations.

``MailStore`` is the only persistence interface the core service needs;
``TokenStore`` stores encrypted refresh tokens for the OAuth flow. Framework
adapters (Django ORM, custom databases, ...) can implement these protocols.
"""
from __future__ import annotations

import os
import sqlite3
import threading
import uuid
from contextlib import contextmanager
from dataclasses import replace
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterator, Protocol, runtime_checkable

from .models import (
    AttachmentSummary,
    InlineImageSummary,
    LoadedAttachment,
    LoadedInlineImage,
    LoadedJob,
    MailJob,
    StoredFile,
    TokenRecord,
)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc)


def _job_from_row(row: sqlite3.Row) -> MailJob:
    return MailJob(
        id=int(row["id"]),
        channel=row["channel"],
        action=row["action"],
        to=row["to_addr"] or "",
        cc=row["cc"] or "",
        bcc=row["bcc"] or "",
        subject=row["subject"] or "",
        body=row["body"] or "",
        body_is_html=bool(row["body_is_html"]),
        in_reply_to=row["in_reply_to"] or "",
        reply_match=row["reply_match"] or "message_id",
        reply_within_days=int(row["reply_within_days"] or 7),
        reply_mode=row["reply_mode"] or "reply",
        recipient_mode=row["recipient_mode"] or "keep",
        reply_target=row["reply_target"] or "current",
        subject_match=row["subject_match"] or "endswith",
        status=row["status"] or "pending",
        error=row["error"] or "",
        detail=row["detail"] or "",
        created_at=_parse_dt(row["created_at"]),
        updated_at=_parse_dt(row["updated_at"]),
    )


def _parse_dt(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        dt = datetime.fromisoformat(value)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt
    except ValueError:
        return None


@runtime_checkable
class MailStore(Protocol):
    """Persistence operations required by :class:`outlook_multichannel.service.MailService`."""

    def create_job(
        self,
        job: MailJob,
        attachments: list[tuple[str, str, bytes]],
        inline_images: list[tuple[str, str, str, bytes]],
    ) -> MailJob:
        """Persist a job and its files.

        ``attachments`` items are ``(filename, content_type, data)``.
        ``inline_images`` items are ``(content_id, filename, content_type, data)``.
        """

    def get_job(self, job_id: int) -> MailJob | None: ...

    def list_jobs(self, limit: int = 10, channel: str | None = None) -> list[MailJob]: ...

    def update_job(
        self,
        job_id: int,
        *,
        status: str | None = None,
        error: str | None = None,
        detail: str | None = None,
    ) -> MailJob | None: ...

    def list_attachments(self, job_id: int) -> list[AttachmentSummary]: ...

    def list_inline_images(self, job_id: int) -> list[InlineImageSummary]: ...

    def get_attachment(self, job_id: int, attachment_id: int) -> StoredFile | None: ...

    def get_inline_image(self, job_id: int, image_id: int) -> StoredFile | None: ...

    def load_job(self, job_id: int) -> LoadedJob | None: ...


@runtime_checkable
class TokenStore(Protocol):
    """Persistence operations required by the OAuth token manager."""

    def save_token(self, email: str, flow: str, refresh_token_enc: str) -> None: ...

    def get_token(self, email: str, flow: str) -> str | None: ...

    def list_tokens(self) -> list[TokenRecord]: ...


class InMemoryTokenStore:
    """Thread-safe in-memory token store (useful for tests/custom stores)."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._tokens: dict[tuple[str, str], tuple[str, datetime]] = {}

    def save_token(self, email: str, flow: str, refresh_token_enc: str) -> None:
        with self._lock:
            self._tokens[(email, flow)] = (refresh_token_enc, _utcnow())

    def get_token(self, email: str, flow: str) -> str | None:
        with self._lock:
            item = self._tokens.get((email, flow))
            return item[0] if item else None

    def list_tokens(self) -> list[TokenRecord]:
        with self._lock:
            return [
                TokenRecord(email=email, flow=flow, updated_at=updated_at)
                for (email, flow), (_enc, updated_at) in sorted(self._tokens.items())
            ]


class MemoryMailStore:
    """In-process store for demos and tests. Implements both ``MailStore`` and ``TokenStore``."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._jobs: dict[int, MailJob] = {}
        self._attachments: dict[int, dict] = {}
        self._inline_images: dict[int, dict] = {}
        self._next_job_id = 1
        self._next_attachment_id = 1
        self._next_inline_id = 1
        self._tokens: dict[tuple[str, str], tuple[str, datetime]] = {}

    # --- jobs -----------------------------------------------------------------
    def create_job(self, job, attachments, inline_images):
        now = _utcnow()
        with self._lock:
            job_id = self._next_job_id
            self._next_job_id += 1
            stored = replace(job, id=job_id, created_at=now, updated_at=now, error="", detail="")
            self._jobs[job_id] = stored
            for filename, content_type, data in attachments:
                att_id = self._next_attachment_id
                self._next_attachment_id += 1
                self._attachments[att_id] = {
                    "id": att_id,
                    "job_id": job_id,
                    "filename": filename,
                    "content_type": content_type,
                    "data": bytes(data),
                }
            for content_id, filename, content_type, data in inline_images:
                img_id = self._next_inline_id
                self._next_inline_id += 1
                self._inline_images[img_id] = {
                    "id": img_id,
                    "job_id": job_id,
                    "content_id": content_id,
                    "filename": filename,
                    "content_type": content_type,
                    "data": bytes(data),
                }
            return replace(stored)

    def get_job(self, job_id: int) -> MailJob | None:
        with self._lock:
            job = self._jobs.get(int(job_id))
            return replace(job) if job else None

    def list_jobs(self, limit: int = 10, channel: str | None = None) -> list[MailJob]:
        with self._lock:
            jobs = [replace(j) for j in self._jobs.values()]
        if channel:
            jobs = [j for j in jobs if j.channel == channel]
        jobs.sort(key=lambda j: j.id or 0, reverse=True)
        return jobs[: max(0, int(limit))]

    def update_job(self, job_id, *, status=None, error=None, detail=None):
        with self._lock:
            job = self._jobs.get(int(job_id))
            if job is None:
                return None
            updates = {"updated_at": _utcnow()}
            if status is not None:
                updates["status"] = status
            if error is not None:
                updates["error"] = error
            if detail is not None:
                updates["detail"] = detail
            updated = replace(job, **updates)
            self._jobs[int(job_id)] = updated
            return replace(updated)

    def list_attachments(self, job_id: int) -> list[AttachmentSummary]:
        with self._lock:
            return [
                AttachmentSummary(
                    id=item["id"],
                    filename=item["filename"],
                    content_type=item["content_type"],
                    size=len(item["data"]),
                )
                for item in self._attachments.values()
                if item["job_id"] == int(job_id)
            ]

    def list_inline_images(self, job_id: int) -> list[InlineImageSummary]:
        with self._lock:
            return [
                InlineImageSummary(
                    id=item["id"],
                    content_id=item["content_id"],
                    filename=item["filename"],
                    content_type=item["content_type"],
                    size=len(item["data"]),
                )
                for item in self._inline_images.values()
                if item["job_id"] == int(job_id)
            ]

    def get_attachment(self, job_id: int, attachment_id: int) -> StoredFile | None:
        with self._lock:
            item = self._attachments.get(int(attachment_id))
            if not item or item["job_id"] != int(job_id):
                return None
            return StoredFile(
                id=item["id"],
                filename=item["filename"],
                content_type=item["content_type"],
                data=item["data"],
            )

    def get_inline_image(self, job_id: int, image_id: int) -> StoredFile | None:
        with self._lock:
            item = self._inline_images.get(int(image_id))
            if not item or item["job_id"] != int(job_id):
                return None
            return StoredFile(
                id=item["id"],
                filename=item["filename"],
                content_type=item["content_type"],
                data=item["data"],
                content_id=item["content_id"],
            )

    def load_job(self, job_id: int) -> LoadedJob | None:
        job = self.get_job(job_id)
        if job is None:
            return None
        with self._lock:
            attachments = [
                LoadedAttachment(item["filename"], item["content_type"], item["data"])
                for item in self._attachments.values()
                if item["job_id"] == int(job_id)
            ]
            inline_images = [
                LoadedInlineImage(
                    item["content_id"], item["filename"], item["content_type"], item["data"]
                )
                for item in self._inline_images.values()
                if item["job_id"] == int(job_id)
            ]
        return LoadedJob(job=job, attachments=attachments, inline_images=inline_images)

    # --- OAuth token store ----------------------------------------------------
    def save_token(self, email: str, flow: str, refresh_token_enc: str) -> None:
        with self._lock:
            self._tokens[(email, flow)] = (refresh_token_enc, _utcnow())

    def get_token(self, email: str, flow: str) -> str | None:
        with self._lock:
            item = self._tokens.get((email, flow))
            return item[0] if item else None

    def list_tokens(self) -> list[TokenRecord]:
        with self._lock:
            return [
                TokenRecord(email=email, flow=flow, updated_at=updated_at)
                for (email, flow), (_enc, updated_at) in sorted(self._tokens.items())
            ]


_SCHEMA = """
CREATE TABLE IF NOT EXISTS jobs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    channel TEXT NOT NULL,
    action TEXT NOT NULL,
    to_addr TEXT NOT NULL DEFAULT '',
    cc TEXT NOT NULL DEFAULT '',
    bcc TEXT NOT NULL DEFAULT '',
    subject TEXT NOT NULL DEFAULT '',
    body TEXT NOT NULL DEFAULT '',
    body_is_html INTEGER NOT NULL DEFAULT 0,
    in_reply_to TEXT NOT NULL DEFAULT '',
    reply_match TEXT NOT NULL DEFAULT 'message_id',
    reply_within_days INTEGER NOT NULL DEFAULT 7,
    reply_mode TEXT NOT NULL DEFAULT 'reply',
    recipient_mode TEXT NOT NULL DEFAULT 'keep',
    reply_target TEXT NOT NULL DEFAULT 'current',
    subject_match TEXT NOT NULL DEFAULT 'endswith',
    status TEXT NOT NULL DEFAULT 'pending',
    error TEXT NOT NULL DEFAULT '',
    detail TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS attachments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    job_id INTEGER NOT NULL REFERENCES jobs(id) ON DELETE CASCADE,
    filename TEXT NOT NULL,
    content_type TEXT NOT NULL DEFAULT 'application/octet-stream',
    size INTEGER NOT NULL DEFAULT 0,
    storage_name TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_attachments_job ON attachments(job_id);
CREATE TABLE IF NOT EXISTS inline_images (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    job_id INTEGER NOT NULL REFERENCES jobs(id) ON DELETE CASCADE,
    content_id TEXT NOT NULL,
    filename TEXT NOT NULL,
    content_type TEXT NOT NULL DEFAULT 'application/octet-stream',
    size INTEGER NOT NULL DEFAULT 0,
    storage_name TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_inline_images_job ON inline_images(job_id);
CREATE TABLE IF NOT EXISTS oauth_tokens (
    email TEXT NOT NULL,
    flow TEXT NOT NULL,
    refresh_token_enc TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (email, flow)
);
"""


class SqliteMailStore:
    """Persistent zero-dependency store: SQLite metadata + files under ``media_dir``.

    Suitable for small/medium single-server deployments, prototypes and tests.
    For larger multi-instance apps implement ``MailStore``/``TokenStore`` on top
    of your existing database/object storage.
    """

    def __init__(self, db_path: str | Path = "outlook_mail.sqlite3", media_dir: str | Path = "outlook_media") -> None:
        self.db_path = Path(db_path)
        self.media_dir = Path(media_dir)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.media_dir.mkdir(parents=True, exist_ok=True)
        for sub in ("attachments", "inline_images"):
            (self.media_dir / sub).mkdir(parents=True, exist_ok=True)
        self._init_schema()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(str(self.db_path), timeout=30)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(_SCHEMA)

    def _write_blob(self, kind: str, filename: str, data: bytes) -> str:
        safe = os.path.basename(filename or "file") or "file"
        storage_name = f"{uuid.uuid4().hex}_{safe}"
        path = self.media_dir / kind / storage_name
        path.write_bytes(data)
        return storage_name

    def _read_blob(self, kind: str, storage_name: str) -> bytes:
        return (self.media_dir / kind / storage_name).read_bytes()

    # --- jobs -----------------------------------------------------------------
    def create_job(self, job: MailJob, attachments, inline_images) -> MailJob:
        now = _utcnow().isoformat()
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO jobs (
                    channel, action, to_addr, cc, bcc, subject, body, body_is_html,
                    in_reply_to, reply_match, reply_within_days, reply_mode,
                    recipient_mode, reply_target, subject_match, status, error,
                    detail, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    job.channel,
                    job.action,
                    job.to,
                    job.cc,
                    job.bcc,
                    job.subject,
                    job.body,
                    1 if job.body_is_html else 0,
                    job.in_reply_to,
                    job.reply_match,
                    int(job.reply_within_days or 7),
                    job.reply_mode,
                    job.recipient_mode,
                    job.reply_target,
                    job.subject_match,
                    job.status or "pending",
                    "",
                    "",
                    now,
                    now,
                ),
            )
            job_id = int(cur.lastrowid)
            for filename, content_type, data in attachments:
                storage_name = self._write_blob("attachments", filename, data)
                conn.execute(
                    "INSERT INTO attachments (job_id, filename, content_type, size, storage_name) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (job_id, filename, content_type, len(data), storage_name),
                )
            for content_id, filename, content_type, data in inline_images:
                storage_name = self._write_blob("inline_images", filename, data)
                conn.execute(
                    "INSERT INTO inline_images (job_id, content_id, filename, content_type, size, storage_name) "
                    "VALUES (?, ?, ?, ?, ?, ?)",
                    (job_id, content_id, filename, content_type, len(data), storage_name),
                )
        result = self.get_job(job_id)
        assert result is not None
        return result

    def get_job(self, job_id: int) -> MailJob | None:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM jobs WHERE id = ?", (int(job_id),)).fetchone()
        return _job_from_row(row) if row else None

    def list_jobs(self, limit: int = 10, channel: str | None = None) -> list[MailJob]:
        limit = max(0, int(limit))
        with self._connect() as conn:
            if channel:
                rows = conn.execute(
                    "SELECT * FROM jobs WHERE channel = ? ORDER BY id DESC LIMIT ?",
                    (channel, limit),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM jobs ORDER BY id DESC LIMIT ?", (limit,)
                ).fetchall()
        return [_job_from_row(row) for row in rows]

    def update_job(self, job_id, *, status=None, error=None, detail=None) -> MailJob | None:
        sets: list[str] = ["updated_at = ?"]
        params: list = [_utcnow().isoformat()]
        if status is not None:
            sets.append("status = ?")
            params.append(status)
        if error is not None:
            sets.append("error = ?")
            params.append(error)
        if detail is not None:
            sets.append("detail = ?")
            params.append(detail)
        params.append(int(job_id))
        with self._connect() as conn:
            cur = conn.execute(f"UPDATE jobs SET {', '.join(sets)} WHERE id = ?", params)
            if cur.rowcount == 0:
                return None
        return self.get_job(job_id)

    def list_attachments(self, job_id: int) -> list[AttachmentSummary]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, filename, content_type, size FROM attachments WHERE job_id = ? ORDER BY id",
                (int(job_id),),
            ).fetchall()
        return [
            AttachmentSummary(
                id=int(row["id"]),
                filename=row["filename"],
                content_type=row["content_type"],
                size=int(row["size"]),
            )
            for row in rows
        ]

    def list_inline_images(self, job_id: int) -> list[InlineImageSummary]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, content_id, filename, content_type, size FROM inline_images "
                "WHERE job_id = ? ORDER BY id",
                (int(job_id),),
            ).fetchall()
        return [
            InlineImageSummary(
                id=int(row["id"]),
                content_id=row["content_id"],
                filename=row["filename"],
                content_type=row["content_type"],
                size=int(row["size"]),
            )
            for row in rows
        ]

    def get_attachment(self, job_id: int, attachment_id: int) -> StoredFile | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM attachments WHERE id = ? AND job_id = ?",
                (int(attachment_id), int(job_id)),
            ).fetchone()
        if not row:
            return None
        return StoredFile(
            id=int(row["id"]),
            filename=row["filename"],
            content_type=row["content_type"],
            data=self._read_blob("attachments", row["storage_name"]),
        )

    def get_inline_image(self, job_id: int, image_id: int) -> StoredFile | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM inline_images WHERE id = ? AND job_id = ?",
                (int(image_id), int(job_id)),
            ).fetchone()
        if not row:
            return None
        return StoredFile(
            id=int(row["id"]),
            filename=row["filename"],
            content_type=row["content_type"],
            data=self._read_blob("inline_images", row["storage_name"]),
            content_id=row["content_id"],
        )

    def load_job(self, job_id: int) -> LoadedJob | None:
        job = self.get_job(job_id)
        if job is None:
            return None
        attachments: list[LoadedAttachment] = []
        inline_images: list[LoadedInlineImage] = []
        with self._connect() as conn:
            att_rows = conn.execute(
                "SELECT filename, content_type, storage_name FROM attachments "
                "WHERE job_id = ? ORDER BY id",
                (int(job_id),),
            ).fetchall()
            img_rows = conn.execute(
                "SELECT content_id, filename, content_type, storage_name FROM inline_images "
                "WHERE job_id = ? ORDER BY id",
                (int(job_id),),
            ).fetchall()
        for row in att_rows:
            attachments.append(
                LoadedAttachment(
                    row["filename"],
                    row["content_type"],
                    self._read_blob("attachments", row["storage_name"]),
                )
            )
        for row in img_rows:
            inline_images.append(
                LoadedInlineImage(
                    row["content_id"],
                    row["filename"],
                    row["content_type"],
                    self._read_blob("inline_images", row["storage_name"]),
                )
            )
        return LoadedJob(job=job, attachments=attachments, inline_images=inline_images)

    # --- OAuth tokens ---------------------------------------------------------
    def save_token(self, email: str, flow: str, refresh_token_enc: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO oauth_tokens (email, flow, refresh_token_enc, updated_at) "
                "VALUES (?, ?, ?, ?) "
                "ON CONFLICT(email, flow) DO UPDATE SET "
                "refresh_token_enc = excluded.refresh_token_enc, updated_at = excluded.updated_at",
                (email, flow, refresh_token_enc, _utcnow().isoformat()),
            )

    def get_token(self, email: str, flow: str) -> str | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT refresh_token_enc FROM oauth_tokens WHERE email = ? AND flow = ?",
                (email, flow),
            ).fetchone()
        return row["refresh_token_enc"] if row else None

    def list_tokens(self) -> list[TokenRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT email, flow, updated_at FROM oauth_tokens ORDER BY email, flow"
            ).fetchall()
        return [
            TokenRecord(email=row["email"], flow=row["flow"], updated_at=_parse_dt(row["updated_at"]))
            for row in rows
        ]
