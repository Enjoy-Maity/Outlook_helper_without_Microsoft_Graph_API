# Integration guide

How to embed Outlook Multichannel in an existing web application, on any of the
supported frameworks, and how the pieces fit together.

## 1. Architecture

```
                         ┌─────────────────────────────────────────────┐
  browser / API client   │  Framework adapter (Django / Flask / FastAPI)│
  ──────────────────────▶│  - parses HTTP, multipart uploads            │
                         │  - serves bundled assets / UI / add-in page  │
                         └───────────────────┬─────────────────────────┘
                                             │ calls plain Python
                         ┌───────────────────▼─────────────────────────┐
                         │  MailService  (service.py)                  │
                         │  - validation, payload building             │
                         │  - data-URI -> CID extraction               │
                         │  - result recording, server send dispatch   │
                         └───────┬───────────────────────┬─────────────┘
                                 │                       │
                   ┌─────────────▼───────────┐   ┌───────▼──────────────┐
                   │ MailStore / TokenStore  │   │ mailers + oauth      │
                   │ (SQLite, memory, ORM,   │   │ SMTP / EWS / dry-run │
                   │  your own database)     │   │ MSAL + Fernet        │
                   └─────────────────────────┘   └──────────────────────┘
```

Nothing in the core imports a web framework. The adapters are optional and
replaceable; the stores are interfaces, not implementations you must keep.

### Channel flows

- **client**: the page creates a job (`POST /jobs/`), then hands the JSON payload
  to the browser extension (native messaging -> Outlook COM native host) or to
  the local helper (`POST http://127.0.0.1:8765/mail-task`). It reports the
  outcome with `POST /jobs/<id>/result/`.
- **addin**: the page creates a job, the Office.js task pane loads
  `/jobs/<id>/payload/`, fills the compose window or opens a reply form, then
  reports the result.
- **server**: the page creates a job and calls `POST /jobs/<id>/send-server/`;
  the server builds the MIME message and sends it over SMTP/EWS (or writes an
  `.eml` dry-run file).

## 2. Framework wiring

### Django

Add the app and include the URLs (see the README). Settings are read from
`settings.OUTLOOK_MULTICHANNEL`:

```python
OUTLOOK_MULTICHANNEL = {
    "outbox_dir": BASE_DIR / "outbox",          # dry-run folder
    # "server_config": ServerChannelConfig(...),
    # "oauth_config": OAuthConfig(...),
    # "service_factory": lambda: MailService(DjangoMailStore()),
    # "oauth_success_redirect": "/mail/connected/",
}
```

The Django adapter ships its own models (`OutlookJob`, `OutlookAttachment`,
`OutlookInlineImage`, `OutlookOAuthToken`) and migration, stored in the
`outlook_multichannel` app label with `outlook_*` tables, so it will not clash
with your app's own tables. File uploads use `MEDIA_ROOT`.

### Flask

```python
from outlook_multichannel import MailService
from outlook_multichannel.integrations.flask import create_blueprint

service = MailService(my_store, url_prefix="/mail/api")
app.register_blueprint(create_blueprint(service, name="outlook", url_prefix="/mail/api"))
```

`create_blueprint` accepts `name`, `url_prefix` and `oauth_success_redirect`
(string or `callable(email)`).

### FastAPI

```python
from outlook_multichannel.integrations.fastapi import create_router

app.include_router(create_router(service, url_prefix="/mail/api", tags=["mail"]))
```

The router needs `python-multipart` for file uploads.

## 3. Storage

The service depends on two protocols (`outlook_multichannel.storage`):

```python
class MailStore(Protocol):
    def create_job(self, job, attachments, inline_images): ...
    def get_job(self, job_id): ...
    def list_jobs(self, limit=10, channel=None): ...
    def update_job(self, job_id, *, status=None, error=None, detail=None): ...
    def list_attachments(self, job_id): ...
    def list_inline_images(self, job_id): ...
    def get_attachment(self, job_id, attachment_id): ...
    def get_inline_image(self, job_id, image_id): ...
    def load_job(self, job_id): ...

class TokenStore(Protocol):
    def save_token(self, email, flow, refresh_token_enc): ...
    def get_token(self, email, flow): ...
    def list_tokens(self): ...
```

Built in:

- `SqliteMailStore(db_path, media_dir)` - persistent, zero dependencies, files on disk
- `MemoryMailStore()` - in-process, also implements `TokenStore` (tests/demos)
- `InMemoryTokenStore()` - token store only
- `DjangoMailStore` - ORM-backed (inside the Django adapter)

Implement both protocols on your existing persistence layer when you already
have a database and file storage - `MailService` does not care how they are stored.

## 4. Server channel

`ServerChannelConfig` (from env or explicit) selects the transport:

| transport | Behaviour |
| --- | --- |
| `""` (default) | Dry run: writes `job_<id>.eml` into `outbox_dir` |
| `smtp` | SMTP submission; XOAUTH2 token or user/password |
| `ews` | Exchange Web Services via `exchangelib` |

OAuth access tokens are minted on demand from refresh tokens stored by the OAuth
flow (`/oauth/start/<flow>/` -> Microsoft login -> `/oauth/callback/`).
`MailService` passes its token provider to the mailers, so `SMTP_OAUTH_TOKEN` /
`EWS_ACCESS_TOKEN` are optional if a mailbox was connected.

The OAuth scopes use the legacy Outlook resource (never Graph):

- `smtp` -> `https://outlook.office.com/SMTP.Send`
- `imap` -> `https://outlook.office.com/IMAP.AccessAsUser.All`
- `ews` -> `https://outlook.office.com/EWS.AccessAsUser.All`

Your Entra ID app registration needs those delegated permissions on
"Office 365 Exchange Online" and a web redirect URI pointing at
`/oauth/callback/` of your deployment.

## 5. URL building

Client payloads contain absolute URLs to attachments and inline images. The
adapters build them from the current request. When embedding the service
elsewhere, pass your own builder:

```python
payload = service.job_payload(job_id, url_builder=lambda job_id, kind, file_id: ...)
# kind is "attachment" or "inline_image"
```

## 6. Security / production

The adapters deliberately keep the demo's permissive behaviour:

- API views are CSRF-exempt (client channels post JSON from localhost pages).
- There is no authentication or authorization.

Before exposing the API, put it behind your app's auth (Django middleware,
Flask-Login, FastAPI dependencies), enforce CSRF or token checks, restrict
origins for the local helper (`OUTLOOK_HELPER_ALLOWED_ORIGINS`), and serve over
HTTPS. The helper binds to `127.0.0.1` only.

## 7. Assets

The adapters serve `assets/web` and `assets/addin` under `<prefix>/assets/`.
`assets/client` (extension/native host/helper/packaging) is never served - it is
distributed to client machines. See [ASSETS.md](ASSETS.md).
