"""Access bundled static/client assets without depending on a web framework."""
from __future__ import annotations

import html
import json
import mimetypes
import uuid
from pathlib import Path

ASSETS_DIR = Path(__file__).resolve().parent / "assets"

# Only browser-facing assets are served through the adapter asset endpoint;
# client sources/packaging stay in the repository for building desktop parts.
SERVABLE_ROOTS = ("web", "addin")

_EXTRA_MIME_TYPES = {
    ".js": "text/javascript",
    ".mjs": "text/javascript",
    ".css": "text/css",
    ".html": "text/html",
    ".svg": "image/svg+xml",
    ".json": "application/json",
    ".xml": "application/xml",
}


def asset_path(relative: str) -> Path:
    """Resolve a path under the package ``assets`` folder (traversal safe)."""
    rel = (relative or "").replace("\\", "/").lstrip("/")
    base = ASSETS_DIR.resolve()
    candidate = (base / rel).resolve()
    try:
        candidate.relative_to(base)
    except ValueError as exc:
        raise FileNotFoundError(f"Asset outside package: {relative}") from exc
    if not candidate.is_file():
        raise FileNotFoundError(f"Asset not found: {relative}")
    return candidate


def read_asset(relative: str) -> bytes:
    return asset_path(relative).read_bytes()


def read_asset_text(relative: str) -> str:
    return asset_path(relative).read_text(encoding="utf-8")


def is_servable(relative: str) -> bool:
    rel = (relative or "").replace("\\", "/").lstrip("/")
    parts = [p for p in rel.split("/") if p]
    if not parts or parts[0] not in SERVABLE_ROOTS or ".." in parts:
        return False
    try:
        asset_path(rel)
    except FileNotFoundError:
        return False
    return True


def content_type_for(relative: str) -> str:
    suffix = Path(relative).suffix.lower()
    if suffix in _EXTRA_MIME_TYPES:
        return _EXTRA_MIME_TYPES[suffix]
    guessed, _ = mimetypes.guess_type(relative)
    return guessed or "application/octet-stream"


def list_assets() -> list[str]:
    """List package-relative asset paths (POSIX separators)."""
    result: list[str] = []
    for path in sorted(ASSETS_DIR.rglob("*")):
        if path.is_file():
            result.append(path.relative_to(ASSETS_DIR).as_posix())
    return result


def render_asset_template(
    relative: str,
    *,
    api_base: str = "/api/outlook",
    asset_base: str | None = None,
) -> str:
    """Render an HTML asset replacing ``{{API_BASE}}`` and ``{{ASSET_BASE}}``."""
    text = read_asset_text(relative)
    api = html.escape((api_base or "").rstrip("/"), quote=True)
    assets = html.escape((asset_base if asset_base is not None else f"{api}/assets").rstrip("/"), quote=True)
    return text.replace("{{API_BASE}}", api).replace("{{ASSET_BASE}}", assets)


def render_addin_manifest(
    origin: str,
    *,
    addin_id: str | None = None,
    display_name: str = "Outlook Multichannel",
    description: str = "Create, fill and reply to Outlook mail from your web application without Microsoft Graph.",
    provider_name: str = "Outlook Multichannel",
    api_prefix: str = "/api/outlook",
) -> str:
    """Render the Office.js add-in manifest for a deployment origin/API prefix."""
    origin = (origin or "").strip().rstrip("/")
    if not origin.startswith(("http://", "https://")):
        raise ValueError("origin must start with http:// or https://")
    prefix = "/" + (api_prefix or "/api/outlook").strip("/")
    if not addin_id:
        addin_id = str(
            uuid.uuid5(uuid.NAMESPACE_URL, f"outlook-multichannel-addin:{origin}:{display_name}")
        )
    replacements = {
        "{{ORIGIN}}": origin,
        "{{API_PREFIX}}": prefix,
        "{{ADDIN_ID}}": addin_id,
        "{{DISPLAY_NAME}}": display_name,
        "{{DESCRIPTION}}": description,
        "{{PROVIDER_NAME}}": provider_name,
    }
    text = read_asset_text("addin/manifest.template.xml")
    for token, value in replacements.items():
        text = text.replace(token, html.escape(value, quote=True))
    return text


def client_asset_dir() -> Path:
    """Filesystem path of the client asset sources (extension/native host/helper/packaging)."""
    return ASSETS_DIR / "client"


def asset_manifest() -> dict:
    """Small JSON description useful for diagnostics/tests."""
    return {
        "assets_dir": str(ASSETS_DIR),
        "servable_roots": list(SERVABLE_ROOTS),
        "files": list_assets(),
    }


__all__ = [
    "ASSETS_DIR",
    "SERVABLE_ROOTS",
    "asset_manifest",
    "asset_path",
    "client_asset_dir",
    "content_type_for",
    "is_servable",
    "list_assets",
    "read_asset",
    "read_asset_text",
    "render_addin_manifest",
    "render_asset_template",
]
