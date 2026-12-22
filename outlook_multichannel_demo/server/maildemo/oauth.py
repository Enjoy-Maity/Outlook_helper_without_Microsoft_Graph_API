"""
Backend OAuth2 (authorization code flow) for the server channel - no Microsoft Graph.

The user confirms in the browser; Django exchanges the code and stores a refresh
token per (email, flow). Mailers mint access tokens on demand.

Scopes use the legacy Outlook resource (https://outlook.office.com/...):
  smtp -> SMTP.Send
  imap -> IMAP.AccessAsUser.All
  ews  -> EWS.AccessAsUser.All

Entra ID app registration needs those delegated permissions on
"Office 365 Exchange Online" and a web redirect URI pointing to /oauth/callback/.

Environment:
  OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET, TENANT_ID (default "common")
  MAIL_TOKEN_KEY  Fernet key used to encrypt refresh tokens at rest, e.g.
                  python -c "from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())"
"""
from __future__ import annotations

import os

from django.core.exceptions import ImproperlyConfigured

SCOPES = {
    "smtp": ["https://outlook.office.com/SMTP.Send"],
    "imap": ["https://outlook.office.com/IMAP.AccessAsUser.All"],
    "ews": ["https://outlook.office.com/EWS.AccessAsUser.All"],
}
RESERVED_SCOPES = ["offline_access", "openid", "profile"]


def _authority() -> str:
    return "https://login.microsoftonline.com/" + os.environ.get("TENANT_ID", "common")


def _client():
    import msal  # pip install msal

    client_id = os.environ.get("OAUTH_CLIENT_ID")
    if not client_id:
        raise ImproperlyConfigured("OAUTH_CLIENT_ID is not set")
    return msal.ConfidentialClientApplication(
        client_id,
        authority=_authority(),
        client_credential=os.environ.get("OAUTH_CLIENT_SECRET"),
    )


def _scopes(flow: str) -> list[str]:
    return SCOPES[flow] + RESERVED_SCOPES


def build_auth_url(redirect_uri: str, flow: str, state: str = "") -> str:
    return _client().get_authorization_request_url(
        _scopes(flow), redirect_uri=redirect_uri, state=state
    )


def exchange_code(code: str, redirect_uri: str, flow: str) -> dict:
    return _client().acquire_token_by_authorization_code(
        code, scopes=_scopes(flow), redirect_uri=redirect_uri
    )


def refresh_access_token(flow: str, refresh_token_value: str) -> dict:
    return _client().acquire_token_by_refresh_token(refresh_token_value, scopes=_scopes(flow))


# --- encrypted token storage ---------------------------------------------------


def _fernet():
    from cryptography.fernet import Fernet  # pip install cryptography

    key = os.environ.get("MAIL_TOKEN_KEY")
    if not key:
        raise ImproperlyConfigured(
            "MAIL_TOKEN_KEY is not set. Generate one with: "
            'python -c "from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())"'
        )
    return Fernet(key.encode())


def encrypt(text: str) -> str:
    return _fernet().encrypt(text.encode()).decode()


def decrypt(text: str) -> str:
    return _fernet().decrypt(text.encode()).decode()


def save_token(email: str, flow: str, refresh_token_value: str):
    from .models import MailOAuthToken

    obj, _ = MailOAuthToken.objects.update_or_create(
        email=email, flow=flow,
        defaults={"refresh_token_enc": encrypt(refresh_token_value)},
    )
    return obj


def get_access_token(email: str, flow: str) -> str:
    """Mint a fresh access token from the stored refresh token ('' if none)."""
    from .models import MailOAuthToken

    obj = MailOAuthToken.objects.filter(email=email, flow=flow).first()
    if obj is None:
        return ""
    result = refresh_access_token(flow, decrypt(obj.refresh_token_enc))
    return result.get("access_token", "")


def connected_tokens():
    from .models import MailOAuthToken

    return list(MailOAuthToken.objects.order_by("email", "flow"))
