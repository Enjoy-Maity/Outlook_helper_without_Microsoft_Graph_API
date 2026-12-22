"""Command line utilities for Outlook Multichannel.

Examples::

    python -m outlook_multichannel list-assets
    python -m outlook_multichannel export-client-assets --out ./client
    python -m outlook_multichannel render-addin-manifest --origin https://mail.example.com --out manifest.xml
"""
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

from . import __version__
from .assets import client_asset_dir, list_assets, render_addin_manifest


def _cmd_list_assets(args: argparse.Namespace) -> int:
    for rel in list_assets():
        print(rel)
    return 0


def _cmd_export_client(args: argparse.Namespace) -> int:
    source = client_asset_dir()
    if not source.is_dir():
        print(f"Client assets not found: {source}", file=sys.stderr)
        return 1
    target = Path(args.out).resolve()
    if target.exists() and any(target.iterdir()) and not args.force:
        print(f"Target is not empty: {target} (use --force to overwrite)", file=sys.stderr)
        return 1
    target.mkdir(parents=True, exist_ok=True)
    shutil.copytree(source, target, dirs_exist_ok=True)
    print(f"Client assets exported to {target}")
    print("  extension/    load as an unpacked browser extension")
    print("  native_host/  Outlook COM native messaging host + source installer")
    print("  local_helper/ background HTTP helper (127.0.0.1:8765)")
    print("  packaging/    build and install scripts for the Windows client package")
    return 0


def _cmd_render_addin_manifest(args: argparse.Namespace) -> int:
    text = render_addin_manifest(
        args.origin,
        addin_id=args.id or None,
        display_name=args.name,
        api_prefix=args.api_prefix,
    )
    if args.out:
        out = Path(args.out)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
        print(f"Add-in manifest written to {out}")
    else:
        print(text)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook-multichannel",
        description="Outlook Multichannel - reusable Outlook mail job API (no Microsoft Graph).",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list-assets", help="List bundled web/add-in/client assets.")
    p_list.set_defaults(func=_cmd_list_assets)

    p_export = sub.add_parser(
        "export-client-assets",
        help="Copy the browser extension, native host, helper and packaging scripts to a folder.",
    )
    p_export.add_argument("--out", required=True, help="Destination folder.")
    p_export.add_argument("--force", action="store_true", help="Allow writing into a non-empty folder.")
    p_export.set_defaults(func=_cmd_export_client)

    p_manifest = sub.add_parser("render-addin-manifest", help="Render the Office.js add-in manifest.")
    p_manifest.add_argument("--origin", required=True, help="Public origin, e.g. https://mail.example.com")
    p_manifest.add_argument("--api-prefix", default="/api/outlook", help="API mount prefix (default /api/outlook).")
    p_manifest.add_argument("--id", default="", help="Add-in GUID (default: generated from origin).")
    p_manifest.add_argument("--name", default="Outlook Multichannel", help="Add-in display name.")
    p_manifest.add_argument("--out", default="", help="Write to this file instead of stdout.")
    p_manifest.set_defaults(func=_cmd_render_addin_manifest)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args) or 0)


__all__ = ["build_parser", "main"]
