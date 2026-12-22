"""Django settings wiring for the integration app.

Configure via ``settings.OUTLOOK_MULTICHANNEL`` or environment variables::

    OUTLOOK_MULTICHANNEL = {
        "url_prefix": "/api/outlook",              # informational (URL include controls it)
        "outbox_dir": BASE_DIR / "outbox",        # dry-run .eml folder (default MEDIA_ROOT/outbox)
        # "server_config": ServerChannelConfig(...),   # optional explicit config
        # "oauth_config": OAuthConfig(...),            # optional explicit config
        # "service_factory": callable_returning_MailService,
    }
"""
from __future__ import annotations

import os

from ...config import OAuthConfig, ServerChannelConfig
from ...service import MailService
from .storage import DjangoMailStore


def build_service() -> MailService:
    from django.conf import settings

    cfg = getattr(settings, "OUTLOOK_MULTICHANNEL", {}) or {}
    server_config = cfg.get("server_config")
    if server_config is None:
        media_root = getattr(settings, "MEDIA_ROOT", "") or ""
        outbox_dir = cfg.get("outbox_dir") or os.path.join(str(media_root), "outbox")
        server_config = ServerChannelConfig.from_env(outbox_dir=outbox_dir)
    oauth_config = cfg.get("oauth_config") or OAuthConfig.from_env()
    return MailService(
        DjangoMailStore(),
        server_config=server_config,
        oauth_config=oauth_config,
        url_prefix=cfg.get("url_prefix", "/api/outlook"),
    )


def get_service() -> MailService:
    from django.conf import settings

    cfg = getattr(settings, "OUTLOOK_MULTICHANNEL", {}) or {}
    factory = cfg.get("service_factory")
    if callable(factory):
        return factory()
    return build_service()


__all__ = ["build_service", "get_service"]
