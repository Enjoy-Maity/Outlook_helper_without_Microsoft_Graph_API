"""
Native messaging host for the "Outlook Native Bridge" Chrome/Edge extension.

The browser starts this process and talks to it over stdin/stdout using
4-byte (native byte order) length-prefixed JSON messages, UTF-8 encoded.

Supported actions:
  ping          -> {"ok": true, ...}
  create        -> creates and displays a draft (with attachments)
  send          -> creates and SENDS the mail (may trigger the Outlook security prompt)
  reply         -> finds the original by Message-ID or subject+recency (subject
                   match mode from "subject_match", default endswith), replies
                   with Outlook's Reply()/ReplyAll(), and merges/cleans To/Cc
                   recipients (see apply_reply_recipients); never falls back to
                   a fresh draft when the original is not found.

HTML bodies: set "html": true to treat "body" as HTML (tables, formatting
and images). Images embedded in HTML can either be remote URLs or cid:
references backed by "inline_images": [{"name": "...", "content_id": "...",
"content_type": "image/png", "url": "..." | "data_b64": "..."}]; the host
downloads them and adds them to the draft as inline attachments with the
matching PR_ATTACH_CONTENT_ID. For replies, the HTML body is placed above
Outlook's quoted original.

Attachments: each item is {"name": "...", "url": "http://.../file"} or
{"name": "...", "data_b64": "..."}. URLs are downloaded to a temp folder.

NEVER print to stdout - it would corrupt the protocol.
"""
from __future__ import annotations

import base64
import html as html_lib
import json
import os
import queue
import re
import struct
import sys
import tempfile
import threading
import traceback
from datetime import datetime, timedelta
from urllib.request import urlopen

def _default_log_path() -> str:
    override = os.environ.get("OUTLOOK_HOST_LOG_PATH")
    if override:
        return override
    if getattr(sys, "frozen", False):
        # Standalone exe: keep logs next to OutlookNativeHost.exe (the install
        # folder, e.g. %LOCALAPPDATA%\OutlookNativeBridge).
        return os.path.join(os.path.dirname(os.path.abspath(sys.executable)), "native_host.log")
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "native_host.log")


LOG_PATH = _default_log_path()


def log(text: str) -> None:
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(text + "\n")
    except OSError:
        pass
    try:
        if sys.stderr is not None:
            print(text, file=sys.stderr, flush=True)
    except Exception:  # noqa: BLE001 - a missing/broken stderr must never kill the host
        pass


def read_message():
    header = sys.stdin.buffer.read(4)
    if len(header) != 4:
        return None
    (length,) = struct.unpack("=I", header)
    if length == 0 or length > 64 * 1024 * 1024:
        return None
    payload = sys.stdin.buffer.read(length)
    if len(payload) != length:
        return None
    return json.loads(payload.decode("utf-8"))


def send_message(message: dict) -> None:
    data = json.dumps(message).encode("utf-8")
    sys.stdout.buffer.write(struct.pack("=I", len(data)))
    sys.stdout.buffer.write(data)
    sys.stdout.buffer.flush()


# --- attachments ---------------------------------------------------------------

def _unique_path(temp_dir: str, name: str) -> str:
    """Temp file path with a basename-based name, avoiding collisions."""
    name = os.path.basename(name or "attachment") or "attachment"
    base, ext = os.path.splitext(name)
    candidate = os.path.join(temp_dir, name)
    counter = 1
    while os.path.exists(candidate):
        candidate = os.path.join(temp_dir, f"{base}_{counter}{ext}")
        counter += 1
    return candidate


def _download_or_decode(att: dict, path: str) -> bool:
    if att.get("url"):
        url = att["url"]
        # Stream with a timeout; never let a slow/stuck download hang the host.
        with urlopen(url, timeout=15) as resp, open(path, "wb") as f:
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                f.write(chunk)
        return True
    if att.get("data_b64"):
        with open(path, "wb") as f:
            f.write(base64.b64decode(att["data_b64"]))
        return True
    return False


def materialize_attachments(attachments: list[dict], temp_dir: str) -> list[str]:
    """Download/decode attachments to local files. Returns the file paths."""
    paths: list[str] = []
    for att in attachments or []:
        if not (att.get("url") or att.get("data_b64")):
            continue
        name = os.path.basename(att.get("name") or "attachment") or "attachment"
        path = _unique_path(temp_dir, name)
        if _download_or_decode(att, path):
            paths.append(path)
    return paths


def materialize_inline_images(inline_images: list[dict], temp_dir: str) -> list[dict]:
    """Download/decode CID images referenced by an HTML body."""
    items: list[dict] = []
    for index, img in enumerate(inline_images or []):
        content_id = str(img.get("content_id") or "").strip().strip("<>")
        if not content_id:
            log(f"inline image {index + 1} skipped: missing content_id")
            continue
        name = os.path.basename(str(img.get("name") or f"inline-{index + 1}")) or f"inline-{index + 1}"
        if not (img.get("url") or img.get("data_b64")):
            log(f"inline image {name!r} skipped: no url/data_b64")
            continue
        path = _unique_path(temp_dir, name)
        _download_or_decode(img, path)
        items.append(
            {
                "path": path,
                "content_id": content_id,
                "name": name,
                "content_type": str(img.get("content_type") or ""),
            }
        )
    return items


# --- Outlook COM ---------------------------------------------------------------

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


def _normalized_subject_matches(normalized: str, target: str, mode: str) -> bool:
    if not normalized or not target:
        return False
    if mode == "startswith":
        return normalized.startswith(target)
    if mode == "contains":
        return target in normalized
    if mode == "exact":
        return normalized == target
    return normalized.endswith(target)  # default: endswith


def subject_matches(candidate_subject: str, query_subject: str, mode: str = "endswith") -> bool:
    """Case-insensitive subject match after stripping RE:/FW:/... prefixes.

    Modes: endswith (default), startswith, contains, exact.
    """
    mode = (mode or "endswith").strip().lower()
    if mode not in SUBJECT_MATCH_MODES:
        mode = "endswith"
    target = normalize_subject(query_subject)
    normalized = normalize_subject(candidate_subject)
    return _normalized_subject_matches(normalized, target, mode)


# System folders that must never be treated as reply originals.
_EXCLUDED_FOLDER_NAMES = {
    "deleted items", "deleted", "trash", "bin",
    "junk email", "junk e-mail", "junk", "spam",
    "outbox",
    "sync issues", "conflicts", "local failures", "server failures",
    "conversation history", "conversation action settings",
    "quick step settings", "social activity notifications",
    "rss subscriptions", "feeds", "yammer root", "team chat",
    "archive", "personmetadata", "externalcontacts", "files",
}
# Drafts is intentionally not excluded as a folder (the Drafts root is part of
# the search), but _is_unsent_item() filters its unsent items out as candidates.


def _is_unsent_item(item) -> bool:
    """True for draft / ghost items that Outlook refuses to Reply() to.

    Drafts and discarded compose items carry MSGFLAG_UNSENT (0x8) in
    PR_MESSAGE_FLAGS and/or have Outlook's sentinel SentOn year 4501. Calling
    Reply() on them raises COM error "Could not send the message.".
    """
    try:
        flags = item.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x0E070003")
        if isinstance(flags, int) and flags & 0x8:  # MSGFLAG_UNSENT
            return True
    except Exception:  # noqa: BLE001 - property missing on some item types
        pass
    try:
        sent_on = item.SentOn
        if sent_on is not None and getattr(sent_on, "year", 9999) < 2000:
            return True
    except Exception:  # noqa: BLE001
        pass
    return False


def iter_mail_folders(outlook, max_folders: int = 500):
    """Yield the mail folders reply search should look at.

    For each store, start from its real default Inbox (plus all subfolders),
    Sent Items and Drafts folders via Store.GetDefaultFolder() (the top-level
    entries in Namespace.Folders are root folders and do not expose
    GetDefaultFolder()) and walk their subtrees. Deleted Items, Junk Email,
    Outbox, sync/conversation folders and other non-mail folders are excluded
    by name and by DefaultItemType, so ghosts in Deleted Items can never win
    the newest-match race.
    """
    namespace = outlook.GetNamespace("MAPI")
    yielded = 0
    seen = set()

    def walk(folder, depth=0):
        nonlocal yielded
        if folder is None or yielded >= max_folders or depth > 10:
            return
        try:
            name = (folder.Name or "").strip().lower()
            if name in _EXCLUDED_FOLDER_NAMES:
                return
            entry_id = folder.EntryID
            is_mail = folder.DefaultItemType == 0  # olMailItem
            children = list(folder.Folders)
        except Exception:  # noqa: BLE001 - folder not accessible
            return
        if entry_id in seen:
            return
        seen.add(entry_id)
        if is_mail:
            yielded += 1
            yield folder
        for child in children:
            yield from walk(child, depth + 1)

    for top in namespace.Folders:
        try:
            store = top.Store
        except Exception:  # noqa: BLE001
            store = None
        got_default = False
        if store is not None:
            for default in (6, 5, 16):  # olFolderInbox, olFolderSentMail, olFolderDrafts
                try:
                    root = store.GetDefaultFolder(default)
                except Exception:  # noqa: BLE001 - some stores have no such folder
                    continue
                got_default = True
                yield from walk(root)
        if not got_default:
            # Public-folder / secondary stores may not expose default folders;
            # fall back to walking non-excluded mail folders under the root.
            try:
                for child in top.Folders:
                    yield from walk(child)
            except Exception:  # noqa: BLE001
                pass


def find_original_by_message_id(outlook, message_id: str):
    """Look for an item whose Internet Message-ID matches. Returns (item, summary)."""
    dasl = '@SQL="http://schemas.microsoft.com/mapi/proptag/0x1035001F" = \'%s\'' % message_id.replace("'", "''")
    folders = 0
    failed = 0
    for folder in iter_mail_folders(outlook):
        folders += 1
        try:
            match = folder.Items.Find(dasl)
            if match:
                if _is_unsent_item(match):
                    log(f"Message-ID search: skipped unsent draft/ghost in {folder.Name!r}")
                    continue
                summary = f"Message-ID search: matched in {folder.Name!r} ({folders} folders scanned)"
                log(summary)
                return match, summary
        except Exception:  # noqa: BLE001 - search is best effort
            failed += 1
            log("message-id search failed on folder %r:\n%s" % (folder.Name, traceback.format_exc()))
    summary = f"Message-ID search: {folders} folders scanned ({failed} failed), no match"
    log(summary)
    return None, summary


def get_current_outlook_item(outlook):
    """The item selected in the active explorer, or open in the active inspector."""
    try:
        explorer = outlook.ActiveExplorer()
        if explorer is not None and explorer.Selection.Count > 0:
            return explorer.Selection.Item(1)
    except Exception:  # noqa: BLE001 - no explorer available
        pass
    try:
        inspector = outlook.ActiveInspector()
        if inspector is not None:
            return inspector.CurrentItem
    except Exception:  # noqa: BLE001 - no inspector available
        pass
    return None


def _to_naive(value):
    """pywin32 returns tz-aware datetimes; make them comparable with datetime.now()."""
    if value is None:
        return None
    try:
        return value.replace(tzinfo=None)
    except AttributeError:  # not a datetime (unlikely)
        return value


def find_original_candidates_by_subject(
    outlook,
    subject: str,
    within_days: int,
    subject_match: str = "endswith",
    max_items: int = 1000,
    max_candidates: int = 8,
):
    """Usable items with a matching subject received within N days, newest first.

    Returns (candidates, summary). Only Inbox (+subfolders), Sent Items and
    Drafts roots are searched (see iter_mail_folders); unsent drafts/ghosts are
    skipped because Outlook's Reply() fails on them with "Could not send the
    message.". Keeping several candidates lets the caller fall back to the next
    newest valid match if Outlook refuses a particular item.
    """
    mode = (subject_match or "endswith").strip().lower()
    if mode not in SUBJECT_MATCH_MODES:
        mode = "endswith"
    target = normalize_subject(subject)
    if not target:
        return [], "Subject search skipped: empty subject"
    cutoff = datetime.now() - timedelta(days=max(1, within_days))
    matches: list[tuple[object, object]] = []
    skipped_unsent = 0
    checked = 0
    folders = 0
    failed = 0
    for folder in iter_mail_folders(outlook):
        folders += 1
        folder_items = 0
        try:
            items = folder.Items
            try:
                items.Sort("[ReceivedTime]", True)  # newest first
                sorted_ok = True
            except Exception:  # noqa: BLE001 - not every folder supports it
                sorted_ok = False
            for item in items:
                checked += 1
                folder_items += 1
                if checked > max_items:
                    break
                try:
                    received = _to_naive(item.ReceivedTime)
                except Exception:  # noqa: BLE001 - non-mail items
                    continue
                if received is None:
                    continue
                if received < cutoff:
                    if sorted_ok:
                        break  # everything after this is older
                    continue
                try:
                    normalized = normalize_subject(item.Subject or "")
                except Exception:  # noqa: BLE001 - some items have no Subject
                    continue
                if _normalized_subject_matches(normalized, target, mode):
                    if _is_unsent_item(item):
                        skipped_unsent += 1
                        continue
                    matches.append((received, item))
        except Exception:  # noqa: BLE001 - search is best effort
            failed += 1
            log("subject search failed on folder %r:\n%s" % (folder.Name, traceback.format_exc()))
            continue
        log(f"  folder {folder.Name!r}: {folder_items} items scanned")
    matches.sort(key=lambda pair: pair[0], reverse=True)
    candidates = [item for _, item in matches[:max_candidates]]
    newest = candidates[0] if candidates else None
    summary = (
        f"Subject search {target!r} ({mode}): {folders} folders ({failed} failed), "
        f"{checked} messages scanned (window: {within_days} days), "
        + (f"{len(matches)} usable match(es), newest {newest.Subject!r}" if newest is not None else "no usable match")
        + (f", skipped {skipped_unsent} unsent draft/ghost(s)" if skipped_unsent else "")
    )
    log(summary)
    return candidates, summary


def find_original_by_subject(outlook, subject: str, within_days: int, subject_match: str = "endswith", max_items: int = 1000):
    """Newest usable item with a matching subject. Returns (item, summary)."""
    candidates, summary = find_original_candidates_by_subject(
        outlook, subject, within_days, subject_match=subject_match, max_items=max_items, max_candidates=1
    )
    return (candidates[0] if candidates else None), summary


def _com_error_text(exc: Exception) -> str:
    """Compact human-readable text for a pywin32 com_error."""
    try:
        args = getattr(exc, "args", ()) or ()
        if len(args) >= 3 and isinstance(args[2], (tuple, list)) and len(args[2]) >= 3:
            source = str(args[2][1] or "").strip()
            description = str(args[2][2] or "").strip()
            if description:
                return f"{source}: {description}" if source else description
    except Exception:  # noqa: BLE001
        pass
    return str(exc)


_SMTP_PROP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
_PROXY_PROP = "http://schemas.microsoft.com/mapi/proptag/0x800F101F"


def _split_address_tokens(value: str) -> list[str]:
    """Split an address list on ; or , outside quotes and angle brackets."""
    tokens: list[str] = []
    buf: list[str] = []
    in_quotes = False
    in_angle = False
    for ch in str(value or ""):
        if ch == '"':
            in_quotes = not in_quotes
        elif ch == "<" and not in_quotes:
            in_angle = True
        elif ch == ">" and not in_quotes:
            in_angle = False
        if ch in ",;" and not in_quotes and not in_angle:
            token = "".join(buf).strip()
            if token:
                tokens.append(token)
            buf = []
        else:
            buf.append(ch)
    token = "".join(buf).strip()
    if token:
        tokens.append(token)
    return tokens


def parse_address_list(value: str) -> list[str]:
    """Parse 'Name <a@b>; c@d' into ['a@b', 'c@d'] (bare names are kept for resolution)."""
    out: list[str] = []
    for token in _split_address_tokens(value):
        match = re.search(r"<([^<>]+)>", token)
        if match:
            token = match.group(1).strip()
        token = token.strip().strip('"').strip("'").strip()
        if token:
            out.append(token)
    return out


def _add_smtp_values(found: set[str], value) -> None:
    if value is None:
        return
    if isinstance(value, str):
        values = [value]
    else:
        try:
            values = list(value)
        except TypeError:
            values = [str(value)]
    for raw in values:
        text = str(raw).strip()
        lower = text.lower()
        if lower.startswith("smtp:"):
            text = text[5:].strip()
        elif ":" in text:
            # Skip SIP:/X500:/SPO:/etc. proxy address entries.
            continue
        if "@" in text:
            found.add(text.lower())


def _entry_addresses(entry) -> set[str]:
    """All SMTP addresses (primary + proxy aliases) for an Outlook AddressEntry."""
    found: set[str] = set()
    if entry is None:
        return found
    try:
        accessor = entry.PropertyAccessor
        for prop in (_SMTP_PROP, _PROXY_PROP):
            try:
                _add_smtp_values(found, accessor.GetProperty(prop))
            except Exception:  # noqa: BLE001 - property not present on every entry type
                pass
    except Exception:  # noqa: BLE001
        pass
    try:
        if entry.Type == "EX":
            user = entry.GetExchangeUser()
            if user is not None:
                primary = getattr(user, "PrimarySmtpAddress", "") or ""
                if "@" in primary:
                    found.add(primary.strip().lower())
        else:
            address = getattr(entry, "Address", "") or ""
            if "@" in address and not address.startswith("/"):
                found.add(address.strip().lower())
    except Exception:  # noqa: BLE001
        pass
    return found


def _entry_primary_smtp(entry) -> str:
    if entry is None:
        return ""
    try:
        value = entry.PropertyAccessor.GetProperty(_SMTP_PROP)
        if value and "@" in str(value):
            return str(value).strip()
    except Exception:  # noqa: BLE001
        pass
    try:
        if entry.Type == "EX":
            user = entry.GetExchangeUser()
            if user is not None:
                primary = getattr(user, "PrimarySmtpAddress", "") or ""
                if primary:
                    return str(primary).strip()
    except Exception:  # noqa: BLE001
        pass
    try:
        address = str(entry.Address or "").strip()
        if "@" in address and not address.startswith("/"):
            return address
    except Exception:  # noqa: BLE001
        pass
    return ""


def _recipient_smtp(recipient) -> str:
    try:
        smtp = _entry_primary_smtp(recipient.AddressEntry)
        if smtp:
            return smtp
    except Exception:  # noqa: BLE001
        pass
    try:
        address = str(recipient.Address or "").strip()
        if "@" in address and not address.startswith("/"):
            return address
    except Exception:  # noqa: BLE001
        pass
    return ""


def get_own_email_addresses(outlook) -> set[str]:
    """Every SMTP address (primary + aliases) of the logged-in Outlook user."""
    found: set[str] = set()
    try:
        namespace = outlook.GetNamespace("MAPI")
    except Exception:  # noqa: BLE001
        return found
    try:
        current_user = namespace.CurrentUser
        found |= _entry_addresses(current_user.AddressEntry)
        try:
            _add_smtp_values(found, current_user.Address)
        except Exception:  # noqa: BLE001
            pass
    except Exception:  # noqa: BLE001
        pass
    try:
        accounts = outlook.Session.Accounts
        for i in range(1, accounts.Count + 1):
            account = accounts.Item(i)
            _add_smtp_values(found, getattr(account, "SmtpAddress", ""))
    except Exception:  # noqa: BLE001
        pass
    return found


def _resolve_address_token(outlook, token: str) -> str:
    """Resolve a form address token (email, display name, DN) to an SMTP address."""
    token = (token or "").strip().strip('"').strip("'")
    if not token:
        return ""
    if "@" in token and not token.startswith("/"):
        return token
    try:
        namespace = outlook.GetNamespace("MAPI")
        recipient = namespace.CreateRecipient(token)
        if recipient.Resolve():
            smtp = _recipient_smtp(recipient)
            if smtp:
                return smtp
    except Exception:  # noqa: BLE001
        pass
    return token


def get_item_recipients(item):
    """Original message recipients split into (to, cc, bcc) SMTP addresses."""
    to: list[str] = []
    cc: list[str] = []
    bcc: list[str] = []
    try:
        recipients = item.Recipients
        for i in range(1, recipients.Count + 1):
            recipient = recipients.Item(i)
            smtp = _recipient_smtp(recipient)
            if not smtp:
                continue
            try:
                recipient_type = int(recipient.Type)
            except Exception:  # noqa: BLE001
                recipient_type = 1
            if recipient_type == 2:
                cc.append(smtp)
            elif recipient_type == 3:
                bcc.append(smtp)
            else:
                to.append(smtp)
    except Exception:  # noqa: BLE001
        pass
    return to, cc, bcc


def get_reply_sender(outlook, reply_draft, original) -> list[str]:
    """The original sender (From) as SMTP address(es)."""
    # PR_SENDER_SMTP_ADDRESS / PR_SENT_REPRESENTING_SMTP_ADDRESS on the original.
    for prop in (
        "http://schemas.microsoft.com/mapi/proptag/0x5D01001F",
        "http://schemas.microsoft.com/mapi/proptag/0x5D02001F",
    ):
        try:
            value = original.PropertyAccessor.GetProperty(prop)
            if value and "@" in str(value):
                return [str(value).strip()]
        except Exception:  # noqa: BLE001 - property not set on some items
            pass

    candidates = []
    try:
        candidates.append(original.SenderEmailAddress)
    except Exception:  # noqa: BLE001
        pass
    resolved: list[str] = []
    for candidate in candidates:
        if not candidate:
            continue
        value = _resolve_address_token(outlook, str(candidate))
        if value and "@" in value:
            resolved.append(value)
    if resolved:
        return _merge_unique(resolved)

    # Last resort: the To recipient of Outlook's default reply draft.
    senders: list[str] = []
    try:
        recipients = reply_draft.Recipients
        for i in range(1, recipients.Count + 1):
            recipient = recipients.Item(i)
            try:
                recipient_type = int(recipient.Type)
            except Exception:  # noqa: BLE001
                recipient_type = 1
            if recipient_type == 1:
                smtp = _recipient_smtp(recipient)
                if smtp:
                    senders.append(smtp)
    except Exception:  # noqa: BLE001
        pass
    return _merge_unique(senders)


def _merge_unique(*lists, exclude: set[str] | None = None) -> list[str]:
    """Merge address lists preserving order, dedupe case-insensitively, drop excluded."""
    excluded = exclude or set()
    seen: set[str] = set()
    merged: list[str] = []
    for items in lists:
        for address in items or []:
            text = str(address or "").strip()
            if not text:
                continue
            key = text.lower()
            if key in excluded or key in seen:
                continue
            seen.add(key)
            merged.append(text)
    return merged


def apply_reply_recipients(outlook, mail, original, mode: str, to: str, cc: str, bcc: str):
    """Fill the reply draft's To/Cc from the original mail plus optional form fields.

    - To merges the original sender (From) with the original To recipients (and
      the form's To field when recipient_mode is replace/add).
    - Cc keeps the original Cc recipients (+ form Cc for replace/add).
    - The current Outlook user's own email addresses (all SMTP proxies) are
      removed from To and Cc after parsing.
    """
    mode = (mode or "keep").strip().lower()
    own = get_own_email_addresses(outlook)
    form_to = [_resolve_address_token(outlook, item) for item in parse_address_list(to)]
    form_cc = [_resolve_address_token(outlook, item) for item in parse_address_list(cc)]
    form_bcc = [_resolve_address_token(outlook, item) for item in parse_address_list(bcc)]
    orig_to, orig_cc, orig_bcc = get_item_recipients(original)
    sender = get_reply_sender(outlook, mail, original)
    log(f"recipients: sender={sender} orig_to={orig_to} orig_cc={orig_cc} own={sorted(own)}")

    if mode == "replace":
        new_to = _merge_unique(form_to, sender, exclude=own)
        new_cc = _merge_unique(form_cc, exclude=own)
        new_bcc = _merge_unique(form_bcc)
    elif mode == "add":
        new_to = _merge_unique(sender, orig_to, form_to, exclude=own)
        new_cc = _merge_unique(orig_cc, form_cc, exclude=own)
        new_bcc = _merge_unique(orig_bcc, form_bcc)
    else:  # keep
        new_to = _merge_unique(sender, orig_to, exclude=own)
        new_cc = _merge_unique(orig_cc, exclude=own)
        new_bcc = _merge_unique(orig_bcc)

    try:
        mail.To = "; ".join(new_to)
    except Exception:  # noqa: BLE001
        log("setting reply To failed:\n" + traceback.format_exc())
    try:
        mail.CC = "; ".join(new_cc)
    except Exception:  # noqa: BLE001
        log("setting reply CC failed:\n" + traceback.format_exc())
    if mode in ("replace", "add") and new_bcc:
        try:
            mail.BCC = "; ".join(new_bcc)
        except Exception:  # noqa: BLE001
            log("setting reply BCC failed:\n" + traceback.format_exc())
    log(
        f"reply recipients: to={new_to} cc={new_cc} "
        f"bcc={new_bcc if mode in ('replace', 'add') else []}"
    )
    return new_to, new_cc, new_bcc if mode in ("replace", "add") else []


def prepend_to_body(mail, body: str, as_html: bool) -> None:
    """Put the new text above Outlook's quoted original, preserving the HTML quote."""
    if not body:
        return
    snippet = body if as_html else html_lib.escape(body).replace("\n", "<br>")
    try:
        mail.HTMLBody = f"<div>{snippet}</div><br>" + (mail.HTMLBody or "")
    except Exception:  # noqa: BLE001 - fall back to plain text
        plain = body if not as_html else html_lib.unescape(re.sub(r"<[^>]+>", " ", body))
        mail.Body = plain + "\n\n" + (mail.Body or "")


def add_inline_images_to_mail(mail, inline_items: list[dict]) -> None:
    """Add CID-backed image attachments referenced from mail.HTMLBody.

    PR_ATTACH_CONTENT_ID (0x3712001F) links the attachment to <img src="cid:...">
    in the HTML body; PR_ATTACH_MIME_TAG (0x370E001F) keeps the image MIME type.
    """
    for item in inline_items:
        log(f"step: adding inline image {item['name']!r} cid={item['content_id']!r}")
        try:
            attachment = mail.Attachments.Add(item["path"])
        except Exception:  # noqa: BLE001
            log("adding inline image attachment failed:\n" + traceback.format_exc())
            continue
        try:
            attachment.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", item["content_id"]
            )
        except Exception:  # noqa: BLE001
            log("setting inline image Content-ID failed:\n" + traceback.format_exc())
        if item.get("content_type"):
            try:
                attachment.PropertyAccessor.SetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x370E001F", item["content_type"]
                )
            except Exception:  # noqa: BLE001
                pass


def get_outlook_app():
    """Attach to a running Outlook if there is one; only start it via COM if not.

    Must be called on the same thread that will use the returned COM object:
    a COM proxy created in another apartment fails dynamic dispatch with
    "Outlook.Application.GetNamespace". The whole mail task therefore runs in
    one worker thread (see run_mail_task_guarded).
    """
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject("Outlook.Application"), "attached to running Outlook"
    except Exception:  # noqa: BLE001 - Outlook not running (or not registered yet)
        pass
    return win32com.client.Dispatch("Outlook.Application"), "started Outlook via COM"


def run_mail_task(msg: dict, on_outlook_ready=None) -> dict:
    action = msg.get("action") or "create"
    to = str(msg.get("to", "")).strip()
    cc = str(msg.get("cc", "")).strip()
    bcc = str(msg.get("bcc", "")).strip()
    subject = str(msg.get("subject", "")).strip()
    body = str(msg.get("body", ""))
    html = bool(msg.get("html", False))
    in_reply_to = str(msg.get("in_reply_to", "")).strip()
    reply_match = str(msg.get("reply_match", "message_id"))
    subject_match = str(msg.get("subject_match", "endswith")).strip().lower() or "endswith"
    within_days = int(msg.get("reply_within_days") or 7)
    reply_mode = str(msg.get("reply_mode", "reply"))
    recipient_mode = str(msg.get("recipient_mode", "keep"))
    reply_target = str(msg.get("reply_target", "current"))
    attachments = msg.get("attachments") or []
    inline_images = msg.get("inline_images") or []

    if action != "reply" and not to and not subject and not body:
        return {"ok": False, "error": "Provide at least one of: to, subject, body"}
    if action == "reply" and not subject and not in_reply_to:
        return {
            "ok": False,
            "error": "Reply needs a Subject (for Subject + recency matching) or an In-Reply-To Message-ID.",
        }

    outlook, how = get_outlook_app()
    log(f"step: {how}")
    if on_outlook_ready is not None:
        on_outlook_ready(how)
    temp_dir = tempfile.mkdtemp(prefix="outlook_host_")
    try:
        log(f"step: materializing {len(attachments)} attachment(s)")
        file_paths = materialize_attachments(attachments, temp_dir)
        log("step: attachments ready")
        log(f"step: materializing {len(inline_images)} inline image(s)")
        inline_items = materialize_inline_images(inline_images, temp_dir)
        log("step: inline images ready")
        use_html = html or bool(inline_items)

        original = None
        candidates = []
        matched_how = ""
        # "Test_1" typed into In-Reply-To is a subject, not a Message-ID - accept it as one.
        search_message_id = in_reply_to if "@" in in_reply_to else ""
        search_subject = subject or (in_reply_to if in_reply_to and not search_message_id else "")

        if action == "reply":
            if reply_target == "current":
                # Reply to whatever the user has selected/open in Outlook - exactly
                # like clicking Reply in Outlook, no searching needed.
                item = get_current_outlook_item(outlook)
                if item is not None:
                    candidates = [item]
                    matched_how = "current Outlook selection"
                else:
                    log("no current Outlook selection, falling back to mailbox search")
        search_summaries = []
        if action == "reply" and not candidates:
            # Preferred strategy first, then fall back to the other one.
            strategies = ["message_id", "subject"] if reply_match == "message_id" else ["subject", "message_id"]
            for strategy in strategies:
                if strategy == "message_id" and search_message_id:
                    found, summary = find_original_by_message_id(outlook, search_message_id)
                    search_summaries.append(summary)
                    if found is not None:
                        candidates = [found]
                elif strategy == "subject" and search_subject:
                    candidates, summary = find_original_candidates_by_subject(
                        outlook, search_subject, within_days, subject_match=subject_match
                    )
                    search_summaries.append(summary)
                if candidates:
                    matched_how = strategy
                    log(f"reply original found via {strategy} ({len(candidates)} candidate(s))")
                    break

        if action == "reply" and not candidates:
            # Do not silently draft a fresh mail - the user wanted a reply.
            detail = "; ".join(search_summaries) or "no searchable criteria (empty subject and no Message-ID)"
            return {
                "ok": False,
                "error": (
                    "Original message not found. %s. "
                    "Tip: select the mail in Outlook and set reply target to 'current'." % detail
                ),
            }

        if action == "reply":
            # Use Outlook's own reply behavior (quoting, threading, recipients)
            # on the newest usable candidate; if Outlook refuses one (e.g. a
            # corrupted/non-replyable item), try the next newest match.
            mail = None
            reply_errors = []
            chosen_index = -1
            for index, candidate in enumerate(candidates):
                log(f"step: creating reply ({reply_mode}) from candidate {index + 1}/{len(candidates)}")
                try:
                    mail = candidate.ReplyAll() if reply_mode == "reply_all" else candidate.Reply()
                    original = candidate
                    chosen_index = index
                    log("step: reply item created")
                    break
                except Exception as exc:  # noqa: BLE001 - try the next matching message
                    info = _com_error_text(exc)
                    try:
                        cand_folder = candidate.Parent.Name
                    except Exception:  # noqa: BLE001
                        cand_folder = "?"
                    try:
                        cand_subject = candidate.Subject
                    except Exception:  # noqa: BLE001
                        cand_subject = "?"
                    log(
                        f"reply candidate {index + 1} failed ({cand_folder!r}, {cand_subject!r}): {info}\n"
                        + traceback.format_exc()
                    )
                    reply_errors.append(f"'{cand_subject}' in folder {cand_folder!r}: {info}")
            if mail is None:
                if len(candidates) == 1 and reply_target == "current":
                    return {
                        "ok": False,
                        "error": (
                            "Outlook could not create a reply from the currently selected message "
                            f"({reply_errors[0] if reply_errors else 'unknown error'}). "
                            "Select a received/sent mail (not an unsent draft) and try again."
                        ),
                    }
                return {
                    "ok": False,
                    "error": (
                        f"Outlook could not create a reply from any of the {len(candidates)} matching message(s): "
                        + "; ".join(reply_errors[:3])
                    ),
                }
            if chosen_index > 0:
                matched_how += f" (candidate {chosen_index + 1})"
            apply_reply_recipients(outlook, mail, original, recipient_mode, to, cc, bcc)
            if subject:
                mail.Subject = subject  # else Outlook's default "RE: ..."
            prepend_to_body(mail, body, use_html)
            try:
                folder_name = original.Parent.Name
                received = original.ReceivedTime
            except Exception:  # noqa: BLE001
                folder_name, received = "?", "?"
            result_msg = (
                f"{'Reply-all' if reply_mode == 'reply_all' else 'Reply'} drafted to "
                f"'{original.Subject}' (folder: {folder_name}, received: {received}, matched via {matched_how})."
            )
        else:
            mail = outlook.CreateItem(0)  # olMailItem
            if to:
                mail.To = to
            if cc:
                mail.CC = cc
            if bcc:
                mail.BCC = bcc
            mail.Subject = subject
            if use_html:
                mail.HTMLBody = body
            else:
                mail.Body = body
            result_msg = "Draft created."

        for path in file_paths:
            log(f"step: adding attachment {os.path.basename(path)!r}")
            mail.Attachments.Add(path)

        add_inline_images_to_mail(mail, inline_items)

        if action == "send":
            log("step: sending")
            mail.Send()
            result_msg = "Message sent through Outlook."
        else:
            log("step: displaying compose window")
            mail.Display(False)
            log("step: compose window displayed")

        return {"ok": True, "message": result_msg, "to": to, "subject": subject}
    finally:
        for name in os.listdir(temp_dir):
            try:
                os.remove(os.path.join(temp_dir, name))
            except OSError:
                pass
        try:
            os.rmdir(temp_dir)
        except OSError:
            pass


def run_mail_task_guarded(msg: dict, startup_timeout: int = 25, total_timeout: int = 140) -> dict:
    """Run a mail task in one worker thread so COM stays in a single apartment.

    The main thread waits for a "started" signal (Outlook attached/started),
    then for the final result. If Outlook hangs inside Dispatch or a COM call,
    the host returns a clear error instead of leaving the browser waiting; the
    worker thread is a daemon and dies when the host process exits.
    """
    progress: queue.Queue = queue.Queue()

    def worker():
        import pythoncom

        # Deliberately no CoUninitialize: tearing down the worker's COM
        # apartment while the host process is still alive makes Outlook close
        # the reply compose window a few seconds after it was displayed.
        # Ending the worker thread / process releases COM naturally.
        pythoncom.CoInitialize()
        try:
            result = run_mail_task(
                msg, on_outlook_ready=lambda how: progress.put(("started", how))
            )
        except Exception as exc:  # noqa: BLE001
            log("mail task failed:\n" + traceback.format_exc())
            result = {"ok": False, "error": str(exc)}
        progress.put(("done", result))

    threading.Thread(target=worker, name="outlook-mail-task", daemon=True).start()
    try:
        kind, value = progress.get(timeout=startup_timeout)
    except queue.Empty:
        return {
            "ok": False,
            "error": (
                "Outlook did not respond within %s seconds. A previous Outlook instance is "
                "probably stuck in the background. Close Outlook (or end OUTLOOK.EXE in Task "
                "Manager), start it again, then retry." % startup_timeout
            ),
        }
    if kind == "done":
        return value
    try:
        _, result = progress.get(timeout=max(1, total_timeout - startup_timeout))
    except queue.Empty:
        return {
            "ok": False,
            "error": (
                "Outlook is still busy after %s seconds; the mail task was stopped. "
                "Check Outlook for a dialog or a stuck window, then retry." % total_timeout
            ),
        }
    return result


def handle(msg: dict) -> dict:
    action = msg.get("action", "create")
    if action == "ping":
        return {"ok": True, "service": "outlook-draft-native-host", "pid": os.getpid()}
    return run_mail_task_guarded(msg)


def main() -> None:
    log("native host started")
    while True:
        try:
            msg = read_message()
        except Exception:
            log("failed to read message:\n" + traceback.format_exc())
            break
        if msg is None:
            break
        send_message(handle(msg))
    log("native host exiting")


if __name__ == "__main__":
    main()
