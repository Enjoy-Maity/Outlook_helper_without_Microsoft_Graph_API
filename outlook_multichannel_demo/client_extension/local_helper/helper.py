"""
Localhost HTTP helper for the "Outlook Native Bridge" client channel.

It reuses the native host's Outlook COM logic and serves it on
http://127.0.0.1:8765:

  GET  /health      -> {"ok": true, "service": "outlook-local-helper", ...}
  POST /mail-task   -> same JSON payload as the extension, same JSON response

It is the fallback/alternative for machines where browser policy blocks native
messaging (e.g. NativeMessagingUserLevelHosts=0) or where the native host is
not installed. It is packaged as a windowed single-file exe (OutlookHelper.exe)
and registered by the installer to run at user logon in the background, so the
client never has to start it manually.

Run from source for development (Windows + desktop Outlook):

  python helper.py

Logs: next to the packaged OutlookHelper.exe when frozen, otherwise
%LOCALAPPDATA%\\OutlookNativeBridge\\helper.log (override the directory with the
OUTLOOK_HELPER_LOG_DIR environment variable).
"""
from __future__ import annotations

import ipaddress
import json
import os
import sys
import tempfile
import threading
import time
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = 8765
VERSION = "1.1.0"
APP_FOLDER = "OutlookNativeBridge"
MAX_BODY_BYTES = 200 * 1024 * 1024  # HTML jobs can carry inline data: images


def _default_log_dir() -> str:
    override = os.environ.get("OUTLOOK_HELPER_LOG_DIR")
    if override:
        try:
            os.makedirs(override, exist_ok=True)
            return override
        except OSError:
            pass
    if getattr(sys, "frozen", False):
        # Packaged exe: keep logs next to OutlookHelper.exe (the install folder,
        # e.g. %LOCALAPPDATA%\OutlookNativeBridge).
        return os.path.dirname(os.path.abspath(sys.executable))
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, APP_FOLDER)
    try:
        os.makedirs(folder, exist_ok=True)
        return folder
    except OSError:
        return tempfile.gettempdir()


LOG_DIR = _default_log_dir()
LOG_PATH = os.path.join(LOG_DIR, "helper.log")
os.environ.setdefault("OUTLOOK_HOST_LOG_PATH", os.path.join(LOG_DIR, "native_host.log"))

# Package native_host with the helper (PyInstaller) or fall back to the sibling
# native_host folder when running from source.
try:
    import native_host  # noqa: E402
except ImportError:  # pragma: no cover - source checkout layout
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "native_host"))
    import native_host  # noqa: E402

# Optional CORS allowlist: comma-separated origins, e.g.
#   OUTLOOK_HELPER_ALLOWED_ORIGINS=https://mailapp.example.com,http://127.0.0.1:8000
# When unset, only loopback and private-network origins are accepted so a public
# website cannot drive Outlook through the helper.
ALLOWED_ORIGINS = [
    item.strip().rstrip("/")
    for item in os.environ.get("OUTLOOK_HELPER_ALLOWED_ORIGINS", "").split(",")
    if item.strip()
]


def _origin_host_is_local(origin: str) -> bool:
    """True for localhost, loopback and RFC1918/link-local origins."""
    from urllib.parse import urlparse

    try:
        host = (urlparse(origin).hostname or "").lower()
    except ValueError:
        return False
    if not host:
        return False
    if host == "localhost" or host.endswith(".localhost"):
        return True
    try:
        address = ipaddress.ip_address(host)
    except ValueError:
        return False
    return address.is_loopback or address.is_private or address.is_link_local

_log_lock = threading.Lock()
_mutex_handle = None


def log(text: str) -> None:
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')} {text}"
    with _log_lock:
        try:
            with open(LOG_PATH, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except OSError:
            pass
    try:
        if sys.stdout is not None:
            print(line, flush=True)
    except Exception:  # noqa: BLE001 - windowed exe has no usable stdout
        pass


def _rotate_log(max_bytes: int = 2 * 1024 * 1024) -> None:
    try:
        if os.path.exists(LOG_PATH) and os.path.getsize(LOG_PATH) > max_bytes:
            old = LOG_PATH + ".old"
            if os.path.exists(old):
                os.remove(old)
            os.replace(LOG_PATH, old)
    except OSError:
        pass


def acquire_single_instance() -> bool:
    """Return False if another helper already holds the per-session mutex."""
    global _mutex_handle
    if os.name != "nt":
        return True
    try:
        import ctypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p]
        kernel32.CreateMutexW.restype = ctypes.c_void_p
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_bool
        handle = kernel32.CreateMutexW(None, False, "Local\\OutlookNativeBridgeHelper")
        last_error = ctypes.get_last_error()
        if not handle:
            return True  # let the port bind be the fallback duplicate check
        if last_error == 183:  # ERROR_ALREADY_EXISTS
            kernel32.CloseHandle(handle)
            return False
        _mutex_handle = handle
        return True
    except Exception:  # noqa: BLE001 - never block startup because of the mutex
        return True


class Handler(BaseHTTPRequestHandler):
    def _origin(self) -> str:
        return (self.headers.get("Origin") or "").rstrip("/")

    def _origin_allowed(self) -> bool:
        origin = self._origin()
        if not origin:
            return True
        if ALLOWED_ORIGINS:
            return origin in ALLOWED_ORIGINS
        return _origin_host_is_local(origin)

    def _set_cors_headers(self) -> None:
        origin = self._origin()
        if ALLOWED_ORIGINS:
            if origin:
                self.send_header("Access-Control-Allow-Origin", origin)
                self.send_header("Vary", "Origin")
        else:
            self.send_header("Access-Control-Allow-Origin", origin or "*")
            if origin:
                self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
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

    def log_message(self, fmt: str, *args) -> None:
        log("%s %s" % (self.address_string(), fmt % args))

    def do_OPTIONS(self) -> None:
        if not self._origin_allowed():
            self._send_json(403, {"ok": False, "error": "origin not allowed"})
            return
        self.send_response(204)
        self._set_cors_headers()
        self.end_headers()

    def do_GET(self) -> None:
        if not self._origin_allowed():
            self._send_json(403, {"ok": False, "error": "origin not allowed"})
            return
        if self.path.rstrip("/") == "/health":
            self._send_json(
                200,
                {
                    "ok": True,
                    "service": "outlook-local-helper",
                    "version": VERSION,
                    "port": PORT,
                    "pid": os.getpid(),
                },
            )
            return
        self._send_json(404, {"ok": False, "error": "not found"})

    def do_POST(self) -> None:
        if not self._origin_allowed():
            self._send_json(403, {"ok": False, "error": "origin not allowed"})
            return
        if self.path.rstrip("/") != "/mail-task":
            self._send_json(404, {"ok": False, "error": "not found"})
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if length < 0 or length > MAX_BODY_BYTES:
            self._send_json(413, {"ok": False, "error": "request body too large"})
            return
        raw = self.rfile.read(length) if length else b"{}"
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            self._send_json(400, {"ok": False, "error": "invalid JSON"})
            return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "JSON object expected"})
            return

        # Outlook COM needs COM initialized on worker threads.
        try:
            import pythoncom

            pythoncom.CoInitialize()
        except Exception as exc:  # noqa: BLE001 - pywin32 missing/broken
            log("COM initialization failed:\n" + traceback.format_exc())
            self._send_json(200, {"ok": False, "error": f"Outlook COM initialization failed: {exc}"})
            return
        try:
            result = native_host.handle(payload)
        except Exception as exc:  # noqa: BLE001 - report to the caller
            log("mail task failed:\n" + traceback.format_exc())
            result = {"ok": False, "error": str(exc)}
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:  # noqa: BLE001
                pass
        if not isinstance(result, dict):
            result = {"ok": False, "error": "unexpected helper result"}
        self._send_json(200, result)


class HelperServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main() -> int:
    _rotate_log()
    log(
        f"Outlook local helper v{VERSION} starting "
        f"(pid={os.getpid()}, frozen={bool(getattr(sys, 'frozen', False))}, log={LOG_PATH})"
    )
    if not acquire_single_instance():
        log("Another Outlook local helper is already running; exiting.")
        return 0
    try:
        server = HelperServer((HOST, PORT), Handler)
    except OSError as exc:
        log(f"Could not listen on http://{HOST}:{PORT}: {exc}")
        return 1
    log(f"Outlook local helper listening on http://{HOST}:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        log("Stopping (KeyboardInterrupt)...")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception:  # noqa: BLE001 - log instead of a hidden crash dialog
        log("Fatal error:\n" + traceback.format_exc())
        sys.exit(1)
