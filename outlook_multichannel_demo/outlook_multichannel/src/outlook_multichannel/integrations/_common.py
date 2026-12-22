"""Small helpers shared by the framework adapters."""
from __future__ import annotations

from datetime import datetime
from typing import Any

from ..assets import content_type_for, is_servable, read_asset, render_asset_template
from ..models import UploadedFile


def to_uploaded(filename: str | None, content_type: str | None, data: bytes) -> UploadedFile:
    return UploadedFile(
        filename=filename or "",
        content_type=(content_type or "").split(";", 1)[0].strip(),
        data=data or b"",
    )


def serialize_token(token: Any) -> dict[str, Any]:
    updated = getattr(token, "updated_at", None)
    return {
        "email": getattr(token, "email", ""),
        "flow": getattr(token, "flow", ""),
        "updated_at": updated.isoformat() if isinstance(updated, datetime) else (str(updated) if updated else None),
    }


def serve_asset(asset_path: str) -> tuple[bytes, str] | None:
    """Return (bytes, content_type) for a browser-servable package asset."""
    if not is_servable(asset_path):
        return None
    try:
        data = read_asset(asset_path)
    except FileNotFoundError:
        return None
    return data, content_type_for(asset_path)


def render_page(asset: str, *, api_base: str) -> str:
    asset_base = api_base.rstrip("/") + "/assets"
    return render_asset_template(asset, api_base=api_base, asset_base=asset_base)


def error_payload(message: str) -> dict[str, str]:
    return {"error": str(message)}
