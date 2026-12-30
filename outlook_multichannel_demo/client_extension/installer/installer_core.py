"""Core install/uninstall logic for the CR Process Automation Outlook Bridge.

Per-user install (HKCU, no admin required):

1. Copy the payload (extension, native host, loopback helper) into
   ``%LOCALAPPDATA%\\CRProcessAutomation\\OutlookBridge``.
2. Write the native-host launcher and manifest.
3. Register the native messaging host for every selected Chromium-based
   browser (Chrome, Edge, Brave, Vivaldi, Opera, Chromium).
4. Register the loopback helper to start at sign-in through a hidden VBS
   launcher (and optionally start it immediately).

All filesystem/registry steps accept an explicit directory or a ``dry_run``
flag so the logic can be tested without touching the real machine.
"""

from __future__ import annotations

import json
import os
import subprocess
import time
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path

try:  # Windows-only; tests patch this module attribute when needed.
    import winreg
except ImportError:  # pragma: no cover - non-Windows import
    winreg = None

HOST_NAME = "com.example.outlook_draft_helper"
EXTENSION_ID = "acciccdpiddkkoehcmdcocajbffjnlec"
APP_FOLDER = Path("CRProcessAutomation") / "OutlookBridge"
HELPER_PORT = 8765
HELPER_HEALTH_URL = f"http://127.0.0.1:{HELPER_PORT}/health"
HELPER_RUN_VALUE = "CRProcessAutomationOutlookHelper"
RUN_KEY_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"


@dataclass(frozen=True)
class Browser:
    key: str
    label: str
    registry_path: str
    extensions_url: str
    executable_candidates: tuple


BROWSERS = (
    Browser(
        "chrome",
        "Google Chrome",
        r"Software\Google\Chrome\NativeMessagingHosts",
        "chrome://extensions/",
        (
            r"%PROGRAMFILES%\Google\Chrome\Application\chrome.exe",
            r"%PROGRAMFILES(X86)%\Google\Chrome\Application\chrome.exe",
            r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe",
        ),
    ),
    Browser(
        "edge",
        "Microsoft Edge",
        r"Software\Microsoft\Edge\NativeMessagingHosts",
        "edge://extensions/",
        (
            r"%PROGRAMFILES(X86)%\Microsoft\Edge\Application\msedge.exe",
            r"%PROGRAMFILES%\Microsoft\Edge\Application\msedge.exe",
        ),
    ),
    Browser(
        "brave",
        "Brave",
        r"Software\BraveSoftware\Brave-Browser\NativeMessagingHosts",
        "brave://extensions/",
        (
            r"%PROGRAMFILES%\BraveSoftware\Brave-Browser\Application\brave.exe",
            r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe",
        ),
    ),
    Browser(
        "vivaldi",
        "Vivaldi",
        r"Software\Vivaldi\NativeMessagingHosts",
        "vivaldi://extensions/",
        (
            r"%LOCALAPPDATA%\Vivaldi\Application\vivaldi.exe",
            r"%PROGRAMFILES%\Vivaldi\Application\vivaldi.exe",
        ),
    ),
    Browser(
        "opera",
        "Opera",
        r"Software\Opera Software\Opera Stable\NativeMessagingHosts",
        "opera://extensions/",
        (
            r"%LOCALAPPDATA%\Programs\Opera\opera.exe",
            r"%PROGRAMFILES%\Opera\opera.exe",
        ),
    ),
    Browser(
        "chromium",
        "Chromium",
        r"Software\Chromium\NativeMessagingHosts",
        "chrome://extensions/",
        (r"%LOCALAPPDATA%\Chromium\Application\chrome.exe",),
    ),
)

BROWSER_BY_KEY = {browser.key: browser for browser in BROWSERS}


def expand_path(path: str, environ=None) -> str:
    environ = os.environ if environ is None else environ

    def _replace(value: str) -> str:
        for key, item in environ.items():
            value = value.replace(f"%{key}%", item)
        return value

    return os.path.expanduser(_replace(path))


def find_browser_executable(browser: Browser, exists=os.path.exists, environ=None) -> str:
    for candidate in browser.executable_candidates:
        expanded = expand_path(candidate, environ)
        if exists(expanded):
            return expanded
    return ""


def detect_browsers(exists=os.path.exists, environ=None) -> list:
    """Chromium-based browsers installed for this user, in BROWSERS order."""
    return [
        browser
        for browser in BROWSERS
        if find_browser_executable(browser, exists=exists, environ=environ)
    ]


def default_install_dir(environ=None) -> Path:
    environ = os.environ if environ is None else environ
    base = environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(base) / APP_FOLDER


def source_root() -> Path:
    """``outlook_bridge/`` (the installer lives in ``outlook_bridge/installer``)."""
    return Path(__file__).resolve().parent.parent


def _make_writable(path: Path) -> None:
    """Clear the Windows read-only attribute so the folder can be replaced."""
    import stat

    for target in [path, *path.rglob("*")]:
        try:
            os.chmod(target, stat.S_IWRITE)
        except OSError:
            pass


def copy_payload(source: Path, install_dir: Path) -> dict:
    """Copy the extension, native host and helper into *install_dir*."""
    import shutil

    install_dir.mkdir(parents=True, exist_ok=True)
    extension_src = source / "extension"
    extension_dst = install_dir / "extension"
    if not extension_src.is_dir():
        raise FileNotFoundError(f"Extension folder not found: {extension_src}")
    if extension_dst.exists():
        _make_writable(extension_dst)
        shutil.rmtree(extension_dst)
    shutil.copytree(extension_src, extension_dst)
    _make_writable(extension_dst)

    copied = {"extension": extension_dst}
    for relative in ("native_host/native_host.py", "local_helper/helper.py"):
        src = source / relative
        if not src.is_file():
            raise FileNotFoundError(f"Bridge file not found: {src}")
        dst = install_dir / Path(relative).name
        shutil.copy2(src, dst)
        copied[Path(relative).name] = dst
    return copied


def write_host_launcher(install_dir: Path, python_path: str) -> Path:
    launcher = install_dir / "run_host.bat"
    host = install_dir / "native_host.py"
    content = f'@echo off\r\n"{python_path}" -u "{host}"\r\n'
    launcher.write_text(content, encoding="ascii")
    return launcher


def write_manifest(install_dir: Path, launcher: Path) -> Path:
    manifest = {
        "name": HOST_NAME,
        "description": (
            "Outlook Bridge native messaging host for CR Process Automation "
            "(Outlook COM)"
        ),
        "path": str(launcher),
        "type": "stdio",
        "allowed_origins": [f"chrome-extension://{EXTENSION_ID}/"],
    }
    path = install_dir / f"{HOST_NAME}.json"
    path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    return path


def native_host_registry_paths(browsers) -> list:
    """Registry subkeys (hive-relative) for the selected browsers."""
    return [rf"{browser.registry_path}\{HOST_NAME}" for browser in browsers]


def register_native_host(browsers, manifest_path: Path, dry_run: bool = False) -> list:
    paths = native_host_registry_paths(browsers)
    if dry_run:
        return paths
    if winreg is None:
        raise OSError("winreg is unavailable (Windows required)")
    for subkey in paths:
        with winreg.CreateKeyEx(
            winreg.HKEY_CURRENT_USER, subkey, 0, winreg.KEY_WRITE
        ) as handle:
            winreg.SetValueEx(handle, "", 0, winreg.REG_SZ, str(manifest_path))
    return paths


def unregister_native_host(browsers, dry_run: bool = False) -> list:
    paths = native_host_registry_paths(browsers)
    if dry_run:
        return paths
    if winreg is None:
        raise OSError("winreg is unavailable (Windows required)")
    removed = []
    for subkey in paths:
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, subkey)
            removed.append(subkey)
        except FileNotFoundError:
            continue
    return removed


def pythonw_path(python_path: str) -> Path:
    """Prefer pythonw.exe so a sign-in launch never opens a console window."""
    executable = Path(python_path)
    if executable.name.lower() == "python.exe":
        candidate = executable.with_name("pythonw.exe")
        if candidate.exists():
            return candidate
    return executable


def autostart_command(install_dir: Path, python_path: str | None = None) -> str:
    pythonw = pythonw_path(python_path or os.sys.executable)
    return f'"{pythonw}" -u "{install_dir / "helper.py"}"'


def install_autostart(
    install_dir: Path, python_path: str | None = None, dry_run: bool = False
) -> str:
    command = autostart_command(install_dir, python_path)
    if dry_run:
        return command
    if winreg is None:
        raise OSError("winreg is unavailable (Windows required)")
    with winreg.CreateKeyEx(
        winreg.HKEY_CURRENT_USER, RUN_KEY_PATH, 0, winreg.KEY_SET_VALUE
    ) as handle:
        winreg.SetValueEx(handle, HELPER_RUN_VALUE, 0, winreg.REG_SZ, command)
    return command


def remove_autostart(dry_run: bool = False) -> bool:
    if dry_run:
        return True
    if winreg is None:
        raise OSError("winreg is unavailable (Windows required)")
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, RUN_KEY_PATH, 0, winreg.KEY_SET_VALUE
        ) as handle:
            winreg.DeleteValue(handle, HELPER_RUN_VALUE)
        return True
    except FileNotFoundError:
        return False


def helper_health(timeout: float = 2.0):
    """The helper's /health JSON, or None when it is not running."""
    try:
        with urllib.request.urlopen(HELPER_HEALTH_URL, timeout=timeout) as response:
            return json.loads(response.read().decode("utf-8"))
    except (urllib.error.URLError, OSError, ValueError):
        return None


def start_helper(
    install_dir: Path, python_path: str | None = None, wait_seconds: float = 5.0
):
    """Start the helper; returns its health JSON or None."""
    if helper_health():
        return helper_health()
    helper = install_dir / "helper.py"
    if not helper.is_file():
        return None
    pythonw = pythonw_path(python_path or os.sys.executable)
    subprocess.Popen(
        [str(pythonw), "-u", str(helper)],
        close_fds=True,
        creationflags=getattr(subprocess, "DETACHED_PROCESS", 0),
    )
    deadline = time.monotonic() + wait_seconds
    while time.monotonic() < deadline:
        time.sleep(0.25)
        health = helper_health()
        if health:
            return health
    return None


def stop_helper() -> bool:
    """Stop the running helper (identified by its /health pid)."""
    health = helper_health()
    if not health:
        return False
    pid = health.get("pid")
    if not isinstance(pid, int):
        return False
    subprocess.run(
        ["taskkill", "/PID", str(pid), "/F"],
        capture_output=True,
        check=False,
    )
    return True


def open_extensions_page(browser: Browser, exists=os.path.exists, environ=None) -> bool:
    executable = find_browser_executable(browser, exists=exists, environ=environ)
    if not executable:
        return False
    subprocess.Popen([executable, browser.extensions_url])
    return True


def open_folder(path: Path) -> None:
    os.startfile(str(path))  # noqa: S606 - Windows shell open


def install(
    browsers,
    install_dir: Path | None = None,
    python_path: str | None = None,
    source: Path | None = None,
    register_startup: bool = True,
    dry_run: bool = False,
) -> dict:
    """Run the full per-user install. ``dry_run`` reports without writing."""
    install_dir = Path(install_dir) if install_dir else default_install_dir()
    python_path = python_path or os.sys.executable
    source = Path(source) if source else source_root()

    report = {
        "browsers": [browser.key for browser in browsers],
        "install_dir": str(install_dir),
        "extension_dir": str(install_dir / "extension"),
        "manifest": "",
        "registry_paths": native_host_registry_paths(browsers),
        "autostart": autostart_command(install_dir, python_path)
        if register_startup
        else "",
        "dry_run": dry_run,
    }
    if dry_run:
        return report

    copy_payload(source, install_dir)
    launcher = write_host_launcher(install_dir, python_path)
    manifest = write_manifest(install_dir, launcher)
    register_native_host(browsers, manifest)
    report["manifest"] = str(manifest)
    if register_startup:
        install_autostart(install_dir, python_path)
    return report


def uninstall(browsers, install_dir: Path | None = None, dry_run: bool = False) -> dict:
    install_dir = Path(install_dir) if install_dir else default_install_dir()
    report = {
        "browsers": [browser.key for browser in browsers],
        "install_dir": str(install_dir),
        "registry_paths": native_host_registry_paths(browsers),
        "autostart_removed": remove_autostart(dry_run=dry_run),
        "helper_stopped": stop_helper() if not dry_run else False,
        "dry_run": dry_run,
    }
    if not dry_run:
        unregister_native_host(browsers)
    return report
