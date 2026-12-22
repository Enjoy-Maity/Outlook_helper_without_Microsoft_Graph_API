"""
Local helper (Windows only) that creates a draft email in the user's installed Outlook
via COM (pywin32). Intended to be called from a browser page (e.g. Django app) on the same machine.

Run:
  pip install -r requirements.txt
  python helper.py

Listens on http://127.0.0.1:8765
"""
from __future__ import annotations

import json
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = 8765
# DEV ONLY: this local helper is meant for local testing on your machine.
# It echoes back whatever Origin the browser sends. Do not ship it like this.


def create_outlook_draft(to: str, cc: str, bcc: str, subject: str, body: str, html: bool) -> dict:
    try:
        import win32com.client  # type: ignore
    except ImportError as e:
        raise RuntimeError(
            "pywin32 is not installed. Run: pip install -r requirements.txt"
        ) from e

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # 0 = olMailItem

    if to:
        mail.To = to
    if cc:
        mail.CC = cc
    if bcc:
        mail.BCC = bcc
    mail.Subject = subject or ""

    if html:
        mail.HTMLBody = body or ""
    else:
        mail.Body = body or ""

    # Display the draft so the user can review/edit/send in Outlook (recommended for first tests).
    mail.Display(False)

    return {
        "ok": True,
        "message": "Draft created and displayed in Outlook.",
        "to": to,
        "subject": subject,
    }


class Handler(BaseHTTPRequestHandler):
    def _set_cors_headers(self) -> None:
        origin = self.headers.get("Origin", "")
        self.send_header("Access-Control-Allow-Origin", origin or "*")
        self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Max-Age", "86400")
        # Chrome "Local Network Access" preflight support
        if self.headers.get("Access-Control-Request-Private-Network") == "true":
            self.send_header("Access-Control-Allow-Private-Network", "true")

    def _send_json(self, status: int, payload: dict) -> None:
        data = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self._set_cors_headers()
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format: str, *args) -> None:  # quieter logs
        sys.stdout.write("%s - - [%s] %s\n" % (self.address_string(), self.log_date_time_string(), format % args))

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self._set_cors_headers()
        self.end_headers()

    def do_GET(self) -> None:
        if self.path.rstrip("/") == "/health":
            self._send_json(200, {"ok": True, "service": "outlook-local-helper", "port": PORT})
            return
        self._send_json(404, {"ok": False, "error": "Not found"})

    def do_POST(self) -> None:
        if self.path.rstrip("/") != "/create-draft":
            self._send_json(404, {"ok": False, "error": "Not found"})
            return

        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        try:
            payload = json.loads(raw.decode("utf-8"))
        except json.JSONDecodeError:
            self._send_json(400, {"ok": False, "error": "Invalid JSON body"})
            return

        to = str(payload.get("to", "")).strip()
        cc = str(payload.get("cc", "")).strip()
        bcc = str(payload.get("bcc", "")).strip()
        subject = str(payload.get("subject", "")).strip()
        body = str(payload.get("body", ""))
        html = bool(payload.get("html", False))

        if not to and not subject and not body:
            self._send_json(400, {"ok": False, "error": "Provide at least one of: to, subject, body"})
            return

        try:
            result = create_outlook_draft(to=to, cc=cc, bcc=bcc, subject=subject, body=body, html=html)
        except Exception as e:
            self._send_json(500, {"ok": False, "error": str(e)})
            return

        self._send_json(200, result)


def main() -> None:
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"Outlook local helper listening on http://{HOST}:{PORT}")
    print("POST /create-draft  |  GET /health")
    print("Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()