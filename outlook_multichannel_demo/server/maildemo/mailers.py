"""
Server-side mailers for the "server" channel - no Microsoft Graph.

Two transports, selected by the MAIL_TRANSPORT environment variable:

  MAIL_TRANSPORT=smtp   SMTP submission (XOAUTH2 with an Outlook OAuth token,
                       or plain user/password for on-prem/dev)
  MAIL_TRANSPORT=ews    Exchange Web Services via exchangelib
  MAIL_TRANSPORT unset  DRY RUN: writes the message as .eml into media/outbox/

Environment variables:

  SMTP:
    SMTP_HOST, SMTP_PORT (default 587), SMTP_USER
    SMTP_OAUTH_TOKEN   bearer token for scope https://outlook.office.com/SMTP.Send
    SMTP_PASSWORD      alternative to the token (on-prem/dev only)
    MAIL_FROM          From address (default: SMTP_USER)

  EWS:
    EWS_EMAIL, EWS_ACCESS_TOKEN   (OAuth)
    or EWS_SERVER, EWS_USERNAME, EWS_PASSWORD   (on-prem/basic)

Getting the OAuth tokens is your application's job (MSAL with the Outlook
scopes, NOT Graph scopes). This demo only consumes them.
"""
from __future__ import annotations

import base64
import mimetypes
import os
import re
import smtplib
import sys
from datetime import date, timedelta
from email import message_from_bytes, policy
from email.message import EmailMessage
from html.parser import HTMLParser
from pathlib import Path

from django.conf import settings
from django.utils import timezone

from .models import MailJob


class MailerError(Exception):
    pass


_PREFIX_RE = re.compile(r"^\s*(re|fw|fwd|aw|sv|vs|antw)\s*(\[\d+\])?\s*:\s*", re.IGNORECASE)


def normalize_subject(subject: str) -> str:
    """Strip RE:/FW:/... prefixes and normalize whitespace + case for matching."""
    text = subject or ""
    previous = None
    while previous != text:
        previous = text
        text = _PREFIX_RE.sub("", text)
    return " ".join(text.split()).strip().lower()


SUBJECT_MATCH_MODES = ("endswith", "startswith", "contains", "exact")


def subject_matches(candidate_subject: str, query_subject: str, mode: str = "endswith") -> bool:
    """Case-insensitive subject match after stripping RE:/FW:/... prefixes.

    Modes: endswith (default), startswith, contains, exact.
    """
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
    return [a.strip() for a in value.replace(";", ",").split(",") if a.strip()]


def _stored_token(email: str, flow: str) -> str:
    """Access token minted from a mailbox connected via /oauth/start/<flow>/ ('' if none)."""
    if not email:
        return ""
    try:
        from .oauth import get_access_token

        return get_access_token(email, flow)
    except Exception as exc:  # noqa: BLE001 - not configured / no token stored is fine
        print(f"Stored OAuth token unavailable for {email} [{flow}]: {exc}", file=sys.stderr)
        return ""


class _HtmlTextExtractor(HTMLParser):
    _BLOCKS = {
        "p", "div", "tr", "h1", "h2", "h3", "h4", "h5", "h6",
        "table", "thead", "tbody", "tfoot", "blockquote", "pre", "hr",
    }

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag in ("script", "style"):
            self._skip += 1
        elif tag == "br":
            self.parts.append("\n")
        elif tag == "li":
            self.parts.append("- ")
        elif tag in ("td", "th"):
            self.parts.append("\t")
        elif tag in self._BLOCKS:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ("script", "style"):
            if self._skip:
                self._skip -= 1
        elif tag in self._BLOCKS or tag == "li":
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(html: str) -> str:
    """Rough plain-text alternative for an HTML body (for multipart/alternative)."""
    parser = _HtmlTextExtractor()
    try:
        parser.feed(html or "")
        parser.close()
        text = "".join(parser.parts)
    except Exception:  # noqa: BLE001 - fallback must never break sending
        text = re.sub(r"<[^>]+>", " ", html or "")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
    out: list[str] = []
    for line in lines:
        if line or (out and out[-1] != ""):
            out.append(line)
    return "\n".join(out).strip()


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


def build_message(job: MailJob, in_reply_to: str = "") -> EmailMessage:
    msg = EmailMessage()
    if job.to:
        msg["To"] = ", ".join(split_addresses(job.to))
    if job.cc:
        msg["Cc"] = ", ".join(split_addresses(job.cc))
    if job.bcc:
        msg["Bcc"] = ", ".join(split_addresses(job.bcc))

    from_addr = os.environ.get("MAIL_FROM") or os.environ.get("SMTP_USER") or "demo@example.com"
    msg["From"] = from_addr
    msg["Subject"] = job.subject or "(no subject)"

    # Reply threading: the client needs the original Message-ID.
    thread_id = in_reply_to or job.in_reply_to
    if thread_id:
        msg["In-Reply-To"] = thread_id
        msg["References"] = thread_id

    inline_images = list(job.inline_images.all())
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
                img.file.open("rb")
                try:
                    data = img.file.read()
                finally:
                    img.file.close()
                maintype, subtype = _split_content_type(img.content_type, img.original_name)
                if maintype != "image":
                    maintype, subtype = "image", "png"
                html_part.add_related(
                    data,
                    maintype=maintype,
                    subtype=subtype,
                    cid=f"<{img.content_id.strip('<>')}>",
                    filename=img.original_name,
                    disposition="inline",
                )
    else:
        msg.set_content(job.body or "")

    for att in job.attachments.all():
        content_type, _ = mimetypes.guess_type(att.original_name)
        if content_type:
            maintype, subtype = content_type.split("/", 1)
        else:
            maintype, subtype = "application", "octet-stream"
        att.file.open("rb")
        try:
            data = att.file.read()
        finally:
            att.file.close()
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=att.original_name)

    return msg


def _dry_run(job: MailJob, msg: EmailMessage) -> str:
    outbox = Path(settings.MEDIA_ROOT) / "outbox"
    outbox.mkdir(parents=True, exist_ok=True)
    path = outbox / f"job_{job.pk}.eml"
    path.write_bytes(bytes(msg))
    return f"Dry run: message written to {path}"


def _resolve_in_reply_to_via_imap(subject: str, within_days: int, subject_match: str = "endswith") -> str:
    """Return the Message-ID of the newest Inbox message whose subject matches.

    Used to add proper threading headers when replying by subject over SMTP.
    Requires IMAP_HOST + IMAP_USER + (IMAP_OAUTH_TOKEN or IMAP_PASSWORD).
    """
    host = os.environ.get("IMAP_HOST", "")
    user = os.environ.get("IMAP_USER", "")
    token = os.environ.get("IMAP_OAUTH_TOKEN", "") or _stored_token(user, "imap")
    password = os.environ.get("IMAP_PASSWORD", "")
    if not (host and user and (token or password)):
        return ""

    import imaplib

    port = int(os.environ.get("IMAP_PORT", "993"))
    cutoff = date.today() - timedelta(days=max(1, within_days))
    target = normalize_subject(subject)
    imap = imaplib.IMAP4_SSL(host, port)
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


def _resolve_in_reply_to(job: MailJob) -> str:
    """Message-ID to thread a reply under: explicit field, or IMAP subject lookup."""
    if job.in_reply_to:
        return job.in_reply_to
    if job.action == MailJob.ACTION_REPLY and job.reply_match == MailJob.REPLY_MATCH_SUBJECT and job.subject:
        try:
            return _resolve_in_reply_to_via_imap(job.subject, job.reply_within_days, job.subject_match)
        except Exception as exc:  # noqa: BLE001 - lookup is best effort
            print(f"IMAP subject lookup failed: {exc}", file=sys.stderr)
    return ""


def _env_bool(name: str, default: bool) -> bool:
    value = os.environ.get(name)
    if value is None:
        return default
    return value.strip().lower() in ("1", "true", "yes", "on")


def _send_smtp(msg: EmailMessage) -> str:
    host = os.environ.get("SMTP_HOST", "smtp.office365.com")
    port = int(os.environ.get("SMTP_PORT", "587"))
    user = os.environ.get("SMTP_USER", "")
    token = os.environ.get("SMTP_OAUTH_TOKEN", "") or _stored_token(user, "smtp")
    password = os.environ.get("SMTP_PASSWORD", "")
    use_ssl = _env_bool("SMTP_USE_SSL", port == 465)
    use_tls = _env_bool("SMTP_USE_TLS", not use_ssl)
    if not user:
        raise MailerError("SMTP_USER is not set.")

    smtp_cls = smtplib.SMTP_SSL if use_ssl else smtplib.SMTP
    with smtp_cls(host, port, timeout=30) as smtp:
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


def _find_ews_original(account, job: MailJob):
    """Locate the message a reply refers to: by Message-ID, else subject within N days."""
    if job.reply_match == MailJob.REPLY_MATCH_MESSAGE_ID and job.in_reply_to:
        original = account.inbox.filter(message_id=job.in_reply_to).first()
        if original is not None:
            return original

    target = normalize_subject(job.subject)
    if not target:
        return None
    cutoff = timezone.now() - timedelta(days=max(1, job.reply_within_days))
    candidates = (
        account.inbox.filter(subject__icontains=target, datetime_received__gte=cutoff)
        .order_by("-datetime_received")
    )
    for item in candidates[:25]:
        if subject_matches(item.subject or "", job.subject, job.subject_match):
            return item
    return None


def _ews_inline_attachment(FileAttachment, img):
    """Best-effort exchange inline-image attachment across exchangelib versions."""
    img.file.open("rb")
    try:
        data = img.file.read()
    finally:
        img.file.close()
    maintype, subtype = _split_content_type(img.content_type, img.original_name)
    content_type = f"{maintype}/{subtype}"
    cid = img.content_id.strip("<>")
    attempts = (
        {
            "name": img.original_name,
            "content": data,
            "content_type": content_type,
            "content_id": cid,
            "is_inline": True,
        },
        {"name": img.original_name, "content": data, "content_type": content_type, "content_id": cid},
        {"name": img.original_name, "content": data},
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


def _send_ews(job: MailJob) -> str:
    try:
        from exchangelib import Account, Configuration, Credentials, DELEGATE, FileAttachment, Mailbox, Message
    except ImportError as exc:
        raise MailerError("exchangelib is not installed. pip install exchangelib") from exc
    try:
        from exchangelib import HTMLBody
    except ImportError:  # pragma: no cover - older exchangelib
        HTMLBody = None

    email = os.environ.get("EWS_EMAIL", "")
    token = os.environ.get("EWS_ACCESS_TOKEN", "") or _stored_token(email, "ews")
    server = os.environ.get("EWS_SERVER", "")
    username = os.environ.get("EWS_USERNAME", "")
    password = os.environ.get("EWS_PASSWORD", "")

    if token and email:
        # exchangelib's credential API differs between versions (4.x vs 5.x):
        # try the known constructor shapes, then just set the token attribute.
        from exchangelib import credentials as ews_credentials

        credentials = None
        for factory in (
            lambda: ews_credentials.OAuth2Credentials(access_token=token),
            lambda: ews_credentials.OAuth2Credentials(client_id="", client_secret="", tenant_id="", access_token=token),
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
        config = Configuration(server="outlook.office365.com", credentials=credentials)
        account = Account(primary_smtp_address=email, config=config, autodiscover=False, access_type=DELEGATE)
    elif server and username and password:
        credentials = Credentials(username=username, password=password)
        config = Configuration(server=server, credentials=credentials)
        account = Account(primary_smtp_address=email or username, config=config, autodiscover=False, access_type=DELEGATE)
    else:
        raise MailerError("Configure EWS via EWS_EMAIL + EWS_ACCESS_TOKEN, or EWS_SERVER + EWS_USERNAME + EWS_PASSWORD.")

    inline_images = list(job.inline_images.all())
    use_html = bool(job.body_is_html or inline_images)
    body_value = HTMLBody(job.body or "") if (use_html and HTMLBody is not None) else (job.body or "")

    if job.action == MailJob.ACTION_REPLY:
        original = _find_ews_original(account, job)
        if original is not None:
            reply_subject = job.subject or original.subject
            if job.reply_mode == MailJob.REPLY_MODE_REPLY_ALL and hasattr(original, "reply_all"):
                reply = original.reply_all(subject=reply_subject, body=body_value)
            else:
                reply = original.reply(subject=reply_subject, body=body_value)
            for att in job.attachments.all():
                att.file.open("rb")
                try:
                    reply.attach(FileAttachment(name=att.original_name, content=att.file.read()))
                finally:
                    att.file.close()
            for img in inline_images:
                inline_att = _ews_inline_attachment(FileAttachment, img)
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
    for att in job.attachments.all():
        att.file.open("rb")
        try:
            message.attach(FileAttachment(name=att.original_name, content=att.file.read()))
        finally:
            att.file.close()
    for img in inline_images:
        inline_att = _ews_inline_attachment(FileAttachment, img)
        if inline_att is not None:
            message.attach(inline_att)
    message.send_and_save()
    return "Sent via EWS"


def send_server_side(job: MailJob) -> str:
    """Execute a job through the server-side channel. Returns a status message."""
    transport = os.environ.get("MAIL_TRANSPORT", "").lower()

    if transport == "ews":
        return _send_ews(job)

    in_reply_to = _resolve_in_reply_to(job)
    msg = build_message(job, in_reply_to)
    if transport == "smtp":
        return _send_smtp(msg)
    return _dry_run(job, msg)
