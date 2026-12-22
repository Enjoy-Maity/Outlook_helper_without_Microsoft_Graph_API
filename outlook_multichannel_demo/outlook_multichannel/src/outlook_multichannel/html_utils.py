"""HTML helpers shared by the web editor and the server channel."""
from __future__ import annotations

import base64
import binascii
import mimetypes
import re
import uuid
from html.parser import HTMLParser
from typing import Any

from .models import DEFAULT_INLINE_IMAGE_BYTES, DEFAULT_MAX_INLINE_IMAGES

_DATA_URI_RE = re.compile(
    r'src=(["\'])(?P<uri>data:image/(?P<subtype>[a-zA-Z0-9.+-]+);base64,(?P<data>[^"\']+))\1',
    re.IGNORECASE,
)
_EXT_BY_SUBTYPE = {
    "jpeg": ".jpg",
    "jpg": ".jpg",
    "png": ".png",
    "gif": ".gif",
    "webp": ".webp",
    "svg+xml": ".svg",
    "bmp": ".bmp",
}


def truthy(value: Any) -> bool:
    return str(value or "").strip().lower() in ("1", "true", "yes", "on")


def clean_content_id(value: str) -> str:
    text = str(value or "").strip().strip("<>").strip()
    text = re.sub(r"\s+", "", text)
    return text[:255]


def new_content_id(domain: str = "outlook-multichannel.local") -> str:
    return f"img-{uuid.uuid4().hex}@{domain}"


def extract_data_uri_images(
    body: str,
    *,
    max_images: int = DEFAULT_MAX_INLINE_IMAGES,
    max_image_bytes: int = DEFAULT_INLINE_IMAGE_BYTES,
) -> tuple[str, list[dict[str, Any]]]:
    """Turn base64 ``data:image/...`` sources in HTML into separate image records.

    Returns ``(rewritten_html, images)``. Each image record has ``filename``,
    ``content_type``, ``content_id`` and ``data`` (bytes). The HTML source is
    rewritten to ``src="cid:<content_id>"`` so the image can travel as a real
    inline MIME part / Outlook attachment on every channel.
    """
    images: list[dict[str, Any]] = []

    def replace(match: re.Match) -> str:
        if len(images) >= max_images:
            return match.group(0)
        raw = re.sub(r"\s+", "", match.group("data"))
        if len(raw) > max_image_bytes * 2:
            return match.group(0)
        try:
            data = base64.b64decode(raw, validate=False)
        except (binascii.Error, ValueError):
            return match.group(0)
        if not data or len(data) > max_image_bytes:
            return match.group(0)
        subtype = match.group("subtype").lower()
        ext = _EXT_BY_SUBTYPE.get(subtype) or mimetypes.guess_extension(f"image/{subtype}") or ".img"
        content_id = new_content_id()
        images.append(
            {
                "filename": f"inline-{len(images) + 1}{ext}",
                "content_type": f"image/{subtype}",
                "content_id": content_id,
                "data": data,
            }
        )
        quote = match.group(1)
        return f"src={quote}cid:{content_id}{quote}"

    html = _DATA_URI_RE.sub(replace, body or "")
    return html, images


class _HtmlTextExtractor(HTMLParser):
    _BLOCKS = {
        "p", "div", "tr", "h1", "h2", "h3", "h4", "h5", "h6",
        "table", "thead", "tbody", "tfoot", "blockquote", "pre", "hr",
    }

    def __init__(self) -> None:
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
    """Rough plain-text alternative for an HTML body (multipart/alternative)."""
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
