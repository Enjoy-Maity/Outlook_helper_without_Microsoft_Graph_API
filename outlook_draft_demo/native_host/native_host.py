"""
Native messaging host for the "Outlook Draft Helper" Chrome/Edge extension.

The browser starts this process and talks to it over stdin/stdout using
4-byte (native byte order) length-prefixed JSON messages, UTF-8 encoded.

NEVER print to stdout here - it would corrupt the protocol.
Diagnostics go to stderr and to native_host.log next to this file.
"""
from __future__ import annotations

import json
import os
import struct
import sys
import traceback

LOG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "native_host.log")


def log(text: str) -> None:
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(text + "\n")
    except OSError:
        pass
    print(text, file=sys.stderr, flush=True)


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


def create_outlook_draft(msg: dict) -> dict:
    import win32com.client  # pywin32, imported lazily so "ping" works without it

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # olMailItem

    to = str(msg.get("to", "")).strip()
    cc = str(msg.get("cc", "")).strip()
    bcc = str(msg.get("bcc", "")).strip()
    subject = str(msg.get("subject", "")).strip()
    body = str(msg.get("body", ""))
    html = bool(msg.get("html", False))

    if not to and not subject and not body:
        return {"ok": False, "error": "Provide at least one of: to, subject, body"}

    if to:
        mail.To = to
    if cc:
        mail.CC = cc
    if bcc:
        mail.BCC = bcc
    mail.Subject = subject
    if html:
        mail.HTMLBody = body
    else:
        mail.Body = body

    # Show the compose window so the user reviews / edits / sends in Outlook.
    mail.Display(False)

    return {
        "ok": True,
        "message": "Draft created and displayed in Outlook.",
        "to": to,
        "subject": subject,
    }


def handle(msg: dict) -> dict:
    action = msg.get("action", "create-draft")
    if action == "ping":
        return {"ok": True, "service": "outlook-draft-native-host", "pid": os.getpid()}
    if action == "create-draft":
        return create_outlook_draft(msg)
    return {"ok": False, "error": f"Unknown action: {action}"}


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
        try:
            response = handle(msg)
        except Exception as exc:  # noqa: BLE001 - report any failure back to the extension
            log("handler failed:\n" + traceback.format_exc())
            response = {"ok": False, "error": str(exc)}
        send_message(response)
    log("native host exiting")


if __name__ == "__main__":
    main()
