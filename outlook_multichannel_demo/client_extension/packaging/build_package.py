#!/usr/bin/env python
"""Build the distributable Windows client package for the `client` channel.

Outputs (under client_extension/dist/):
  OutlookNativeBridge-<version>/        ready-to-run folder
    OutlookHelper.exe                    windowed standalone helper (HTTP 127.0.0.1:8765)
    OutlookNativeHost.exe                standalone native-messaging host (stdio)
    OutlookNativeBridge-extension.zip    compressed browser extension
    Install-OutlookBridge.cmd / .ps1
    Uninstall-OutlookBridge.cmd / .ps1
    README.md                            client installation guide
  OutlookNativeBridge-<version>.zip      the folder above, zipped (single download)
  OutlookNativeBridge-extension.zip      standalone compressed extension

Requirements: run with the project's .venv Python (which has pywin32 + PyInstaller):
  .venv\\Scripts\\python.exe client_extension\\packaging\\build_package.py
"""
from __future__ import annotations

import json
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

PACKAGING_DIR = Path(__file__).resolve().parent
CLIENT_DIR = PACKAGING_DIR.parent
EXT_DIR = CLIENT_DIR / "extension"
NATIVE_HOST_DIR = CLIENT_DIR / "native_host"
LOCAL_HELPER_DIR = CLIENT_DIR / "local_helper"
INSTALL_SRC_DIR = PACKAGING_DIR / "install"
DIST_DIR = CLIENT_DIR / "dist"
CLIENT_README = PACKAGING_DIR / "CLIENT_README.md"
ICON_PATH = PACKAGING_DIR / "assets" / "app.ico"

EXT_ZIP_NAME = "OutlookNativeBridge-extension.zip"
EXT_FOLDER_NAME = "OutlookNativeBridge-extension"

# pywin32 is imported lazily inside helper/native_host functions, so PyInstaller
# cannot see these imports statically.
PYWIN32_HIDDEN_IMPORTS = [
    "win32com",
    "win32com.client",
    "win32com.client.dynamic",
    "win32com.client.gencache",
    "pythoncom",
    "pywintypes",
    "win32timezone",
    "win32api",
]


def read_manifest() -> dict:
    with open(EXT_DIR / "manifest.json", encoding="utf-8") as f:
        return json.load(f)


def remove_tree(path: Path) -> None:
    """Remove a directory tree, retrying briefly on Windows file locks (OneDrive/AV)."""
    if not path.exists():
        return
    for attempt in range(5):
        try:
            for root, dirs, files in os.walk(path):
                for name in files + dirs:
                    target = os.path.join(root, name)
                    try:
                        os.chmod(target, stat.S_IWRITE | stat.S_IREAD)
                    except OSError:
                        pass
            shutil.rmtree(path)
            return
        except FileNotFoundError:
            return
        except PermissionError:
            if attempt == 4:
                raise
            time.sleep(0.6 * (attempt + 1))


def make_zip(src_dir: Path, dest_zip: Path, top_folder: str, *, skip_names: set[str] | None = None) -> None:
    skip_names = skip_names or set()
    dest_zip.parent.mkdir(parents=True, exist_ok=True)
    if dest_zip.exists():
        dest_zip.unlink()
    with zipfile.ZipFile(dest_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for path in sorted(src_dir.rglob("*")):
            if not path.is_file():
                continue
            rel = path.relative_to(src_dir)
            if any(part == "__pycache__" or part in skip_names for part in rel.parts):
                continue
            arcname = f"{top_folder}/{rel.as_posix()}"
            zf.write(path, arcname)


def run_pyinstaller(args: list[str]) -> None:
    extra = ["--icon", str(ICON_PATH)] if ICON_PATH.is_file() else []
    cmd = [sys.executable, "-m", "PyInstaller", *extra, *args]
    print("+", " ".join(cmd), flush=True)
    subprocess.run(cmd, check=True)


def main() -> int:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print(
            "PyInstaller is not installed in this Python. Install it into the project venv:\n"
            "  uv pip install --python .venv\\Scripts\\python.exe pyinstaller\n"
            "then re-run this script with .venv\\Scripts\\python.exe.",
            file=sys.stderr,
        )
        return 1

    manifest = read_manifest()
    version = str(manifest.get("version", "1.0.0"))
    package_name = f"OutlookNativeBridge-{version}"
    stage_dir = DIST_DIR / package_name
    release_zip = DIST_DIR / f"{package_name}.zip"
    dist_ext_zip = DIST_DIR / EXT_ZIP_NAME

    for required in (
        EXT_DIR / "manifest.json",
        LOCAL_HELPER_DIR / "helper.py",
        NATIVE_HOST_DIR / "native_host.py",
        INSTALL_SRC_DIR / "Install-OutlookBridge.ps1",
        INSTALL_SRC_DIR / "Install-OutlookBridge.cmd",
        INSTALL_SRC_DIR / "Uninstall-OutlookBridge.ps1",
        INSTALL_SRC_DIR / "Uninstall-OutlookBridge.cmd",
        CLIENT_README,
    ):
        if not required.is_file():
            print(f"Missing required file: {required}", file=sys.stderr)
            return 1

    work_root = Path(tempfile.mkdtemp(prefix="outlook_bridge_build_"))
    bin_out = work_root / "bin"
    bin_out.mkdir(parents=True, exist_ok=True)
    success = False
    try:
        # --- 1) Standalone exes -------------------------------------------------
        run_pyinstaller(
            [
                "--noconfirm",
                "--clean",
                "--onefile",
                "--windowed",
                "--name",
                "OutlookHelper",
                "--distpath",
                str(bin_out),
                "--workpath",
                str(work_root / "helper-work"),
                "--specpath",
                str(work_root / "helper-spec"),
                "--paths",
                str(NATIVE_HOST_DIR),
                "--hidden-import",
                "native_host",
                *[arg for name in PYWIN32_HIDDEN_IMPORTS for arg in ("--hidden-import", name)],
                str(LOCAL_HELPER_DIR / "helper.py"),
            ]
        )
        run_pyinstaller(
            [
                "--noconfirm",
                "--clean",
                "--onefile",
                "--console",
                "--name",
                "OutlookNativeHost",
                "--distpath",
                str(bin_out),
                "--workpath",
                str(work_root / "native-work"),
                "--specpath",
                str(work_root / "native-spec"),
                *[arg for name in PYWIN32_HIDDEN_IMPORTS for arg in ("--hidden-import", name)],
                str(NATIVE_HOST_DIR / "native_host.py"),
            ]
        )

        helper_exe = bin_out / "OutlookHelper.exe"
        native_exe = bin_out / "OutlookNativeHost.exe"
        for exe in (helper_exe, native_exe):
            if not exe.is_file():
                raise RuntimeError(f"PyInstaller did not produce {exe}")

        # --- 2) Stage folder ----------------------------------------------------
        remove_tree(stage_dir)
        stage_dir.mkdir(parents=True, exist_ok=True)

        shutil.copy2(helper_exe, stage_dir / "OutlookHelper.exe")
        shutil.copy2(native_exe, stage_dir / "OutlookNativeHost.exe")
        for name in (
            "Install-OutlookBridge.cmd",
            "Install-OutlookBridge.ps1",
            "Uninstall-OutlookBridge.cmd",
            "Uninstall-OutlookBridge.ps1",
        ):
            shutil.copy2(INSTALL_SRC_DIR / name, stage_dir / name)
        shutil.copy2(CLIENT_README, stage_dir / "README.md")

        # --- 3) Compressed extension -------------------------------------------
        stage_ext_zip = stage_dir / EXT_ZIP_NAME
        make_zip(EXT_DIR, stage_ext_zip, EXT_FOLDER_NAME)
        shutil.copy2(stage_ext_zip, dist_ext_zip)

        # Validate the extension archive layout.
        with zipfile.ZipFile(stage_ext_zip) as zf:
            names = set(zf.namelist())
            expected = f"{EXT_FOLDER_NAME}/manifest.json"
            if expected not in names:
                raise RuntimeError(f"Extension zip is missing {expected}")
            print(f"Extension zip: {len(names)} files, {stage_ext_zip.stat().st_size / 1024:.1f} KB")

        # --- 4) Zip the release folder -----------------------------------------
        make_zip(stage_dir, release_zip, package_name)

        # --- 5) Summary ---------------------------------------------------------
        print()
        print("Build complete:")
        print(f"  folder : {stage_dir}")
        for item in sorted(stage_dir.iterdir()):
            print(f"           {item.name}  ({item.stat().st_size / 1024:.1f} KB)")
        print(f"  release: {release_zip}  ({release_zip.stat().st_size / (1024 * 1024):.1f} MB)")
        print(f"  ext zip: {dist_ext_zip}  ({dist_ext_zip.stat().st_size / 1024:.1f} KB)")
        success = True
        return 0
    finally:
        if success:
            shutil.rmtree(work_root, ignore_errors=True)
        else:
            print(f"Build failed; PyInstaller work files kept in: {work_root}", file=sys.stderr)


if __name__ == "__main__":
    raise SystemExit(main())
