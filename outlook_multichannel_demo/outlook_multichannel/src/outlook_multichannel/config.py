"""Configuration dataclasses for the server channel and OAuth token flow.

Every dataclass can be built explicitly (tests, DI) or from environment
variables with ``from_env()``. Environment names match the demo application so
existing deployments can migrate without changing their secrets.
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default)


def _env_bool(name: str, default: bool | None) -> bool | None:
    value = os.environ.get(name)
    if value is None or not value.strip():
        return default
    return value.strip().lower() in ("1", "true", "yes", "on")


def _env_int(name: str, default: int) -> int:
    value = os.environ.get(name)
    if value is None or not value.strip():
        return default
    try:
        return int(value)
    except ValueError:
        return default


@dataclass
class SmtpConfig:
    host: str = "smtp.office365.com"
    port: int = 587
    user: str = ""
    oauth_token: str = ""
    password: str = ""
    from_addr: str = ""
    use_ssl: bool | None = None
    use_tls: bool | None = None
    timeout: int = 30

    @classmethod
    def from_env(cls) -> "SmtpConfig":
        return cls(
            host=_env("SMTP_HOST", "smtp.office365.com"),
            port=_env_int("SMTP_PORT", 587),
            user=_env("SMTP_USER"),
            oauth_token=_env("SMTP_OAUTH_TOKEN"),
            password=_env("SMTP_PASSWORD"),
            from_addr=_env("MAIL_FROM") or _env("SMTP_USER"),
            use_ssl=_env_bool("SMTP_USE_SSL", None),
            use_tls=_env_bool("SMTP_USE_TLS", None),
            timeout=_env_int("SMTP_TIMEOUT", 30),
        )


@dataclass
class ImapConfig:
    host: str = ""
    port: int = 993
    user: str = ""
    oauth_token: str = ""
    password: str = ""

    @classmethod
    def from_env(cls) -> "ImapConfig":
        return cls(
            host=_env("IMAP_HOST"),
            port=_env_int("IMAP_PORT", 993),
            user=_env("IMAP_USER"),
            oauth_token=_env("IMAP_OAUTH_TOKEN"),
            password=_env("IMAP_PASSWORD"),
        )


@dataclass
class EwsConfig:
    email: str = ""
    access_token: str = ""
    server: str = ""
    username: str = ""
    password: str = ""

    @classmethod
    def from_env(cls) -> "EwsConfig":
        return cls(
            email=_env("EWS_EMAIL"),
            access_token=_env("EWS_ACCESS_TOKEN"),
            server=_env("EWS_SERVER"),
            username=_env("EWS_USERNAME"),
            password=_env("EWS_PASSWORD"),
        )


@dataclass
class ServerChannelConfig:
    """Settings for the server-side channel.

    ``transport``: ``""`` (dry run, writes ``.eml`` into ``outbox_dir``),
    ``"smtp"`` or ``"ews"``.
    """

    transport: str = ""
    smtp: SmtpConfig = field(default_factory=SmtpConfig)
    imap: ImapConfig = field(default_factory=ImapConfig)
    ews: EwsConfig = field(default_factory=EwsConfig)
    outbox_dir: Path = Path("outbox")

    @classmethod
    def from_env(cls, outbox_dir: str | Path | None = None) -> "ServerChannelConfig":
        resolved_outbox = outbox_dir or _env("OUTBOX_DIR") or "outbox"
        return cls(
            transport=_env("MAIL_TRANSPORT").strip().lower(),
            smtp=SmtpConfig.from_env(),
            imap=ImapConfig.from_env(),
            ews=EwsConfig.from_env(),
            outbox_dir=Path(resolved_outbox),
        )


@dataclass
class OAuthConfig:
    client_id: str = ""
    client_secret: str = ""
    tenant_id: str = "common"
    token_key: str = ""

    @classmethod
    def from_env(cls) -> "OAuthConfig":
        return cls(
            client_id=_env("OAUTH_CLIENT_ID"),
            client_secret=_env("OAUTH_CLIENT_SECRET"),
            tenant_id=_env("TENANT_ID", "common") or "common",
            token_key=_env("MAIL_TOKEN_KEY"),
        )
