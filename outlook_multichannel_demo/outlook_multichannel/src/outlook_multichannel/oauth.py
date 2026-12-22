"""Framework-neutral OAuth2 authorization-code flow for the server channel.

Uses the legacy Outlook resource scopes (SMTP.Send, IMAP.AccessAsUser.All,
EWS.AccessAsUser.All) and Microsoft Authentication Library (MSAL) - never
Microsoft Graph. Refresh tokens are encrypted with Fernet before being handed
to the configured ``TokenStore``.
"""
from __future__ import annotations

import logging

from .config import OAuthConfig
from .models import TokenRecord
from .storage import TokenStore

logger = logging.getLogger(__name__)

SCOPES: dict[str, list[str]] = {
    "smtp": ["https://outlook.office.com/SMTP.Send"],
    "imap": ["https://outlook.office.com/IMAP.AccessAsUser.All"],
    "ews": ["https://outlook.office.com/EWS.AccessAsUser.All"],
}
RESERVED_SCOPES = ["offline_access", "openid", "profile"]
FLOWS = tuple(SCOPES.keys())


class OAuthError(Exception):
    """Base error for OAuth configuration or exchange failures."""


class OAuthNotConfigured(OAuthError):
    """Raised when required MSAL/Fernet settings or libraries are missing."""


class OAuthManager:
    def __init__(self, config: OAuthConfig, token_store: TokenStore) -> None:
        self.config = config
        self.token_store = token_store

    # --- MSAL -----------------------------------------------------------------
    def _authority(self) -> str:
        tenant = self.config.tenant_id or "common"
        return f"https://login.microsoftonline.com/{tenant}"

    def _scopes(self, flow: str) -> list[str]:
        if flow not in SCOPES:
            raise OAuthError(f"Unknown OAuth flow: {flow}")
        return SCOPES[flow] + RESERVED_SCOPES

    def _client(self):
        try:
            import msal  # type: ignore
        except ImportError as exc:  # pragma: no cover - exercised when extra missing
            raise OAuthNotConfigured(
                "msal is not installed. Install the 'oauth' extra: pip install 'outlook-multichannel[oauth]'"
            ) from exc
        if not self.config.client_id:
            raise OAuthNotConfigured("OAUTH_CLIENT_ID is not set")
        return msal.ConfidentialClientApplication(
            self.config.client_id,
            authority=self._authority(),
            client_credential=self.config.client_secret or None,
        )

    def build_auth_url(self, redirect_uri: str, flow: str, state: str = "") -> str:
        return self._client().get_authorization_request_url(
            self._scopes(flow), redirect_uri=redirect_uri, state=state
        )

    def exchange_code(self, code: str, redirect_uri: str, flow: str) -> dict:
        return self._client().acquire_token_by_authorization_code(
            code, scopes=self._scopes(flow), redirect_uri=redirect_uri
        )

    def refresh_access_token(self, flow: str, refresh_token_value: str) -> dict:
        return self._client().acquire_token_by_refresh_token(
            refresh_token_value, scopes=self._scopes(flow)
        )

    # --- encrypted token storage ---------------------------------------------
    def _fernet(self):
        try:
            from cryptography.fernet import Fernet  # type: ignore
        except ImportError as exc:  # pragma: no cover - exercised when extra missing
            raise OAuthNotConfigured(
                "cryptography is not installed. Install the 'oauth' extra: "
                "pip install 'outlook-multichannel[oauth]'"
            ) from exc
        if not self.config.token_key:
            raise OAuthNotConfigured(
                "MAIL_TOKEN_KEY is not set. Generate one with: "
                'python -c "from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())"'
            )
        return Fernet(self.config.token_key.encode())

    def encrypt(self, text: str) -> str:
        return self._fernet().encrypt(text.encode()).decode()

    def decrypt(self, text: str) -> str:
        return self._fernet().decrypt(text.encode()).decode()

    def save_token(self, email: str, flow: str, refresh_token_value: str) -> None:
        self.token_store.save_token(email, flow, self.encrypt(refresh_token_value))

    def get_access_token(self, email: str, flow: str) -> str:
        """Mint a fresh access token from the stored refresh token ('' if none)."""
        if not email:
            return ""
        encrypted = self.token_store.get_token(email, flow)
        if not encrypted:
            return ""
        result = self.refresh_access_token(flow, self.decrypt(encrypted))
        return str(result.get("access_token", "") or "")

    def access_token_or_empty(self, email: str, flow: str) -> str:
        """Best-effort token lookup used by mail transports."""
        try:
            return self.get_access_token(email, flow)
        except Exception as exc:  # noqa: BLE001 - missing config/token is non-fatal fallback
            logger.warning("Stored OAuth token unavailable for %s [%s]: %s", email, flow, exc)
            return ""

    def connected_tokens(self) -> list[TokenRecord]:
        return self.token_store.list_tokens()

    def complete_authorization(self, code: str, redirect_uri: str, flow: str) -> str:
        """Exchange an authorization code, store the refresh token and return the email."""
        if flow not in SCOPES:
            raise OAuthError(f"Unknown OAuth flow: {flow}")
        result = self.exchange_code(code, redirect_uri, flow)
        if "access_token" not in result:
            detail = (
                result.get("error_description")
                or result.get("error")
                or str(result)
            )
            raise OAuthError(f"Token exchange failed: {detail}")
        claims = result.get("id_token_claims") or {}
        account = result.get("account") or {}
        email = claims.get("preferred_username") or (
            account.get("username") if isinstance(account, dict) else ""
        )
        if not email:
            raise OAuthError("Could not determine the mailbox email")
        refresh_value = result.get("refresh_token", "")
        if not refresh_value:
            raise OAuthError(
                "No refresh token returned - make sure offline_access is consented"
            )
        self.save_token(email, flow, refresh_value)
        return str(email)
