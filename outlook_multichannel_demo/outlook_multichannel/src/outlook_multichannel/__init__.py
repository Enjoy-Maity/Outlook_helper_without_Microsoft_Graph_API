"""Outlook Multichannel - reusable mail job API core (no Microsoft Graph).

This top-level package is framework-neutral. Import :class:`MailService`,
pick a storage backend (:class:`SqliteMailStore` or :class:`MemoryMailStore`)
and mount one of the optional adapters::

    from outlook_multichannel import MailService, SqliteMailStore
    from outlook_multichannel.integrations.flask import create_blueprint

    service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
    app.register_blueprint(create_blueprint(service))

The ``integrations`` subpackage holds optional Django/Flask/FastAPI adapters;
the ``assets`` package data holds the browser extension, native host, helper,
Office.js task pane and web UI scripts.
"""
from __future__ import annotations

__version__ = "1.0.0"

from .assets import (
    ASSETS_DIR,
    asset_path,
    client_asset_dir,
    read_asset,
    render_addin_manifest,
)
from .config import (
    EwsConfig,
    ImapConfig,
    OAuthConfig,
    ServerChannelConfig,
    SmtpConfig,
)
from .html_utils import (
    clean_content_id,
    extract_data_uri_images,
    html_to_text,
    new_content_id,
    truthy,
)
from .mailers import (
    MailerError,
    build_message,
    normalize_subject,
    send_server_side,
    split_addresses,
    subject_matches,
)
from .models import (
    CHANNELS,
    JobCreateInput,
    MailJob,
    StoredFile,
    TokenRecord,
    UploadedFile,
)
from .oauth import OAuthError, OAuthManager, OAuthNotConfigured, SCOPES
from .service import (
    DEFAULT_URL_PREFIX,
    MailService,
    NotFoundError,
    OutlookError,
    ValidationError,
    job_input_from_mapping,
)
from .storage import (
    InMemoryTokenStore,
    MemoryMailStore,
    SqliteMailStore,
)

__all__ = [
    "__version__",
    "ASSETS_DIR",
    "CHANNELS",
    "DEFAULT_URL_PREFIX",
    "EwsConfig",
    "ImapConfig",
    "InMemoryTokenStore",
    "JobCreateInput",
    "MailJob",
    "MailService",
    "MailerError",
    "MemoryMailStore",
    "NotFoundError",
    "OAuthConfig",
    "OAuthError",
    "OAuthManager",
    "OAuthNotConfigured",
    "OutlookError",
    "SCOPES",
    "ServerChannelConfig",
    "SmtpConfig",
    "SqliteMailStore",
    "StoredFile",
    "TokenRecord",
    "UploadedFile",
    "ValidationError",
    "asset_path",
    "build_message",
    "clean_content_id",
    "client_asset_dir",
    "extract_data_uri_images",
    "html_to_text",
    "job_input_from_mapping",
    "new_content_id",
    "normalize_subject",
    "read_asset",
    "render_addin_manifest",
    "send_server_side",
    "split_addresses",
    "subject_matches",
    "truthy",
]
