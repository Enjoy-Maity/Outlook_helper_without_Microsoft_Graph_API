"""Framework-neutral server-side mailers for the "server" channel.

Transports are selected by ``ServerChannelConfig.transport``:

* ``""`` (default) - dry run: writes the message as ``.eml`` into ``outbox_dir``
* ``"smtp"``       - SMTP submission (XOAUTH2 bearer token or user/password)
* ``"ews"``        - Exchange Web Services via ``exchangelib``

OAuth access tokens can come from explicit config values or from a
``token_provider(email, flow) -> access_token`` callback (wired to the stored
refresh tokens by :class:`outlook_multichannel.service.MailService`).
"""
from __future__ import annotations

import base64
import imaplib
import mimetypes
import re
import smtplib
import sys
from datetime import date, datetime, timedelta, timezone
from email import message_from_bytes, policy
from email.message import EmailMessage
from pathlib import Path
from typing import Callable

from .config import ServerChannelConfig
from .html_utils import html_to_text
from .models import LoadedInlineImage, LoadedJob

TokenProvider = Callable[[str, str], str]


class MailerError(Exception):
    """Raised when the server channel cannot build or deliver a message."""


_PREFIX_RE = re.compile(r"^\s*(re|fw|fwd|aw|sv|vs|antw)\s*(\[\d+\])?\s*:\s*", re.IGNORECASE)

SUBJECT_MATCH_MODES = ("endswith", "startswith", "contains", "exact")


def normalize_subject(subject: str) -> str:
    """Strip RE:/FW:/... prefixes and normalize whitespace + case for matching."""
    text = subject or ""
    previous = None
    while previous != text:
        previous = text
        text = _PREFIX_RE.sub("", text)
    return " ".join(text.split()).strip().lower()


def subject_matches(candidate_subject: str, query_subject: str, mode: str = "endswith") -> bool:
    """Case-insensitive subject match after stripping RE:/FW:/... prefixes."""
    mode = (mode or "endswith").strip().lower()
    if mode not in SUBJECT_MATCH_MODES:
        mode = "endswith"
    target = normalize_subject(query_subject)
    normalized = normalize_subject(candidate_subject)
    if not target or not normalized:
        return False
    if mode == "startswith":
        return normalized.startswith(target)
    if mode == "contains":
        return target in normalized
    if mode == "exact":
        return normalized == target
    return normalized.endswith(target)


def split_addresses(value: str) -> list[str]:
    return [a.strip() for a in (value or "").replace(";", ",").split(",") if a.strip()]


def _split_content_type(content_type: str, filename: str = "") -> tuple[str, str]:
    ctype = (content_type or "").split(";", 1)[0].strip().lower()
    if "/" in ctype:
        maintype, subtype = ctype.split("/", 1)
        if maintype and subtype:
            return maintype, subtype
    guessed, _ = mimetypes.guess_type(filename or "")
    if guessed and "/" in guessed:
        return tuple(guessed.split("/", 1))  # type: ignore[return-value]
    return "application", "octet-stream"


def build_message(
    loaded: LoadedJob,
    config: ServerChannelConfig,
    in_reply_to: str = "",
) -> EmailMessage:
    """Build the MIME message for a job (HTML alternative, inline CID images, attachments)."""
    job = loaded.job
    msg = EmailMessage()
    if job.to:
        msg["To"] = ", ".join(split_addresses(job.to))
    if job.cc:
        msg["Cc"] = ", ".join(split_addresses(job.cc))
    if job.bcc:
        msg["Bcc"] = ", ".join(split_addresses(job.bcc))

    from_addr = config.smtp.from_addr or config.smtp.user or "outlook-multichannel@localhost"
    msg["From"] = from_addr
    msg["Subject"] = job.subject or "(no subject)"

    thread_id = in_reply_to or job.in_reply_to
    if thread_id:
        msg["In-Reply-To"] = thread_id
        msg["References"] = thread_id

    inline_images = list(loaded.inline_images)
    if job.body_is_html or inline_images:
        html_body = job.body or ""
        msg.set_content(html_to_text(html_body))
        msg.add_alternative(html_body, subtype="html")
        if inline_images:
            # Attach CID images to the HTML part so it becomes multipart/related
            # inside multipart/alternative; regular attachments stay in the
            # outer multipart/mixed.
            html_part = msg.get_payload()[1]
            for img in inline_images:
                maintype, subtype = _split_content_type(img.content_type, img.filename)
                if maintype != "image":
                    maintype, subtype = "image", "png"
                html_part.add_related(
                    img.data,
                    maintype=maintype,
                    subtype=subtype,
                    cid=f"<{img.content_id.strip('<>')}>",
                    filename=img.filename,
                    disposition="inline",
                )
    else:
        msg.set_content(job.body or "")

    for att in loaded.attachments:
        maintype, subtype = _split_content_type(att.content_type, att.filename)
        msg.add_attachment(att.data, maintype=maintype, subtype=subtype, filename=att.filename)

    return msg


def _dry_run(loaded: LoadedJob, msg: EmailMessage, config: ServerChannelConfig) -> str:
    outbox = Path(config.outbox_dir)
    outbox.mkdir(parents=True, exist_ok=True)
    path = outbox / f"job_{loaded.job.id}.eml"
    path.write_bytes(bytes(msg))
    return f"Dry run: message written to {path}"


def _resolve_in_reply_to_via_imap(
    subject: str,
    within_days: int,
    subject_match: str,
    config: ServerChannelConfig,
    token_provider: TokenProvider | None,
) -> str:
    """Return the Message-ID of the newest Inbox message whose subject matches."""
    imap_cfg = config.imap
    host = imap_cfg.host
    user = imap_cfg.user
    token = imap_cfg.oauth_token or (token_provider(user, "imap") if token_provider else "")
    password = imap_cfg.password
    if not (host and user and (token or password)):
        return ""

    cutoff = date.today() - timedelta(days=max(1, within_days))
    imap = imaplib.IMAP4_SSL(host, imap_cfg.port)
    try:
        if token:
            auth = f"user={user}\x01auth=Bearer {token}\x01\x01".encode()
            imap.authenticate("XOAUTH2", lambda _challenge: auth)
        else:
            imap.login(user, password)
        imap.select("INBOX", readonly=True)
        term = subject.replace('"', " ").replace("\\", " ")
        typ, data = imap.search(None, f'(SINCE {cutoff.strftime("%d-%b-%Y")} SUBJECT "{term}")')
        if typ != "OK" or not data or not data[0]:
            return ""
        for msg_id in reversed(data[0].split()[-20:]):  # newest first
            typ, parts = imap.fetch(msg_id, "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID SUBJECT)])")
            if typ != "OK" or not parts:
                continue
            header = message_from_bytes(parts[0][1] or b"", policy=policy.default)
            if not subject_matches(str(header.get("Subject", "")), subject, subject_match):
                continue
            message_id = str(header.get("Message-ID", "")).strip()
            if message_id:
                return message_id
        return ""
    finally:
        try:
            imap.logout()
        except Exception:  # noqa: BLE001
            pass


def _resolve_in_reply_to(
    loaded: LoadedJob,
    config: ServerChannelConfig,
    token_provider: TokenProvider | None,
) -> str:
    """Message-ID to thread a reply under: explicit field, or IMAP subject lookup."""
    job = loaded.job
    if job.in_reply_to:
        return job.in_reply_to
    if job.action == "reply" and job.reply_match == "subject" and job.subject:
        try:
            return _resolve_in_reply_to_via_imap(
                job.subject, job.reply_within_days, job.subject_match, config, token_provider
            )
        except Exception as exc:  # noqa: BLE001 - lookup is best effort
            print(f"IMAP subject lookup failed: {exc}", file=sys.stderr)
    return ""


def _send_smtp(msg: EmailMessage, config: ServerChannelConfig, token_provider: TokenProvider | None) -> str:
    smtp_cfg = config.smtp
    host = smtp_cfg.host
    port = int(smtp_cfg.port or 587)
    user = smtp_cfg.user
    token = smtp_cfg.oauth_token or (token_provider(user, "smtp") if token_provider else "")
    password = smtp_cfg.password
    use_ssl = smtp_cfg.use_ssl if smtp_cfg.use_ssl is not None else port == 465
    use_tls = smtp_cfg.use_tls if smtp_cfg.use_tls is not None else (not use_ssl)
    if not user:
        raise MailerError("SMTP_USER is not set.")

    smtp_cls = smtplib.SMTP_SSL if use_ssl else smtplib.SMTP
    with smtp_cls(host, port, timeout=smtp_cfg.timeout or 30) as smtp:
        smtp.ehlo()
        if use_tls and not use_ssl:
            smtp.starttls()
            smtp.ehlo()
        if token:
            auth = f"user={user}\x01auth=Bearer {token}\x01\x01".encode()
            code, resp = smtp.docmd("AUTH", "XOAUTH2 " + base64.b64encode(auth).decode())
            if code not in (235, 503):
                raise MailerError(f"SMTP XOAUTH2 failed: {code} {resp!r}")
        elif password:
            smtp.login(user, password)
        else:
            raise MailerError("Set SMTP_OAUTH_TOKEN or SMTP_PASSWORD.")
        smtp.send_message(msg)
    return f"Sent via SMTP ({host}:{port}) as {user}"


def _find_ews_original(account, job):
    """Locate the message a reply refers to: by Message-ID, else subject within N days."""
    if job.reply_match == "message_id" and job.in_reply_to:
        original = account.inbox.filter(message_id=job.in_reply_to).first()
        if original is not None:
            return original

    target = normalize_subject(job.subject)
    if not target:
        return None
    cutoff = datetime.now(timezone.utc) - timedelta(days=max(1, job.reply_within_days))
    candidates = (
        account.inbox.filter(subject__icontains=target, datetime_received__gte=cutoff)
        .order_by("-datetime_received")
    )
    for item in candidates[:25]:
        if subject_matches(item.subject or "", job.subject, job.subject_match):
            return item
    return None


def _ews_inline_attachment(FileAttachment, img: LoadedInlineImage, data: bytes):
    """Best-effort Exchange inline-image attachment across exchangelib versions."""
    maintype, subtype = _split_content_type(img.content_type, img.filename)
    content_type = f"{maintype}/{subtype}"
    cid = img.content_id.strip("<>")
    attempts = (
        {
            "name": img.filename,
            "content": data,
            "content_type": content_type,
            "content_id": cid,
            "is_inline": True,
        },
        {"name": img.filename, "content": data, "content_type": content_type, "content_id": cid},
        {"name": img.filename, "content": data},
    )
    attachment = None
    for kwargs in attempts:
        try:
            attachment = FileAttachment(**kwargs)
            break
        except TypeError:
            continue
    if attachment is None:
        return None
    for attr, value in (("content_id", cid), ("content_type", content_type), ("is_inline", True)):
        try:
            setattr(attachment, attr, value)
        except Exception:  # noqa: BLE001 - read-only/unsupported attrs differ by version
            pass
    return attachment


def _send_ews(loaded: LoadedJob, config: ServerChannelConfig, token_provider: TokenProvider | None) -> str:
    try:
        from exchangelib import (  # type: ignore
            Account,
            Configuration,
            Credentials,
            DELEGATE,
            FileAttachment,
            Mailbox,
            Message,
        )
    except ImportError as exc:
        raise MailerError("exchangelib is not installed. pip install exchangelib") from exc
    try:
        from exchangelib import HTMLBody  # type: ignore
    except ImportError:  # pragma: no cover - older exchangelib
        HTMLBody = None

    job = loaded.job
    ews = config.ews
    email = ews.email
    token = ews.access_token or (token_provider(email, "ews") if token_provider else "")
    server = ews.server
    username = ews.username
    password = ews.password

    if token and email:
        # exchangelib's credential API differs between versions (4.x vs 5.x):
        # try the known constructor shapes, then just set the token attribute.
        from exchangelib import credentials as ews_credentials

        credentials = None
        for factory in (
            lambda: ews_credentials.OAuth2Credentials(access_token=token),
            lambda: ews_credentials.OAuth2Credentials(
                client_id="", client_secret="", tenant_id="", access_token=token
            ),
            lambda: ews_credentials.OAuth2AuthorizationCodeCredentials(access_token=token),
            lambda: ews_credentials.OAuth2Credentials(client_id="", client_secret="", tenant_id=""),
        ):
            try:
                credentials = factory()
                break
            except TypeError:
                continue
        if credentials is None:
            raise MailerError("Unsupported exchangelib OAuth credential API; check the installed version.")
        try:
            credentials.access_token = token  # honored by most exchangelib versions
        except Exception:  # noqa: BLE001
            pass
        ews_config = Configuration(server="outlook.office365.com", credentials=credentials)
        account = Account(
            primary_smtp_address=email,
            config=ews_config,
            autodiscover=False,
            access_type=DELEGATE,
        )
    elif server and username and password:
        credentials = Credentials(username=username, password=password)
        ews_config = Configuration(server=server, credentials=credentials)
        account = Account(
            primary_smtp_address=email or username,
            config=ews_config,
            autodiscover=False,
            access_type=DELEGATE,
        )
    else:
        raise MailerError(
            "Configure EWS via EWS_EMAIL + EWS_ACCESS_TOKEN, or EWS_SERVER + EWS_USERNAME + EWS_PASSWORD."
        )

    inline_images = list(loaded.inline_images)
    use_html = bool(job.body_is_html or inline_images)
    body_value = (
        HTMLBody(job.body or "") if (use_html and HTMLBody is not None) else (job.body or "")
    )

    if job.action == "reply":
        original = _find_ews_original(account, job)
        if original is not None:
            reply_subject = job.subject or original.subject
            if job.reply_mode == "reply_all" and hasattr(original, "reply_all"):
                reply = original.reply_all(subject=reply_subject, body=body_value)
            else:
                reply = original.reply(subject=reply_subject, body=body_value)
            for att in loaded.attachments:
                reply.attach(FileAttachment(name=att.filename, content=att.data))
            for img in inline_images:
                inline_att = _ews_inline_attachment(FileAttachment, img, img.data)
                if inline_att is not None:
                    reply.attach(inline_att)
            reply.send()
            return f"Replied via EWS to '{original.subject}'"

    message = Message(
        account=account,
        folder=account.sent,
        subject=job.subject or "(no subject)",
        body=body_value,
        to_recipients=[Mailbox(email_address=a) for a in split_addresses(job.to)],
        cc_recipients=[Mailbox(email_address=a) for a in split_addresses(job.cc)],
        bcc_recipients=[Mailbox(email_address=a) for a in split_addresses(job.bcc)],
    )
    for att in loaded.attachments:
        message.attach(FileAttachment(name=att.filename, content=att.data))
    for img in inline_images:
        inline_att = _ews_inline_attachment(FileAttachment, img, img.data)
        if inline_att is not None:
            message.attach(inline_att)
    message.send_and_save()
    return "Sent via EWS"


def send_server_side(
    loaded: LoadedJob,
    config: ServerChannelConfig,
    token_provider: TokenProvider | None = None,
) -> str:
    """Execute a job through the server-side channel. Returns a status message."""
    transport = (config.transport or "").strip().lower()

    if transport == "ews":
        return _send_ews(loaded, config, token_provider)

    in_reply_to = _resolve_in_reply_to(loaded, config, token_provider)
    msg = build_message(loaded, config, in_reply_to)
    if transport == "smtp":
        return _send_smtp(msg, config, token_provider)
    if transport not in ("", "dry-run", "dryrun", "dry_run"):
        raise MailerError(f"Unknown MAIL_TRANSPORT: {config.transport!r} (use smtp, ews or leave empty)")
    return _dry_run(loaded, msg, config)
