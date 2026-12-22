# Outlook Multichannel

Reusable Outlook mail-automation API for Python web apps - **no Microsoft Graph**.
Draft, send and reply to Outlook mail with attachments and rich HTML (tables, inline
images) through three channels:

| Channel | Path to Outlook | Good for |
| --- | --- | --- |
| `client` | Browser extension + native host **or** background helper (`127.0.0.1:8765`) -> Outlook COM | Using the user's own desktop Outlook profile |
| `addin` | Office.js task pane inside Outlook | Outlook desktop/web where COM is unavailable |
| `server` | SMTP (OAuth2/password), EWS via exchangelib, or dry-run `.eml` | Sending on the user's behalf from the server |

The project is split into a **framework-neutral core** and **thin adapters** for
Django, Flask and FastAPI, plus **client-side assets** (browser extension, native
host, helper, Office.js task pane, web UI).

```
outlook_multichannel/
├── pyproject.toml
├── README.md                          this file
├── docs/
│   ├── INTEGRATION.md                 architecture + how to wire it into any framework
│   ├── API.md                         HTTP API contract (endpoints, payloads, errors)
│   └── ASSETS.md                      server-served vs client-distributed assets
├── examples/
│   ├── django/                        minimal Django project
│   ├── flask/                         minimal Flask app
│   └── fastapi/                       minimal FastAPI app
├── tests/                             unittest suite (core + all three adapters)
└── src/outlook_multichannel/
    ├── __init__.py                    public exports
    ├── models.py                      dataclasses + constants (framework-neutral)
    ├── config.py                      SMTP/IMAP/EWS/OAuth configuration
    ├── service.py                     MailService - the orchestration facade
    ├── storage.py                     MailStore/TokenStore protocols, memory + SQLite stores
    ├── mailers.py                     server channel: SMTP / EWS / dry-run MIME building
    ├── oauth.py                       OAuth2 authorization-code flow + encrypted tokens
    ├── html_utils.py                  data-URI extraction, HTML -> text
    ├── assets.py                      access bundled assets, render add-in manifest
    ├── cli.py                         `python -m outlook_multichannel ...`
    ├── integrations/
    │   ├── django/                    Django app: models, migrations, views, urls, settings
    │   ├── flask.py                   Flask blueprint
    │   └── fastapi.py                 FastAPI router
    └── assets/
        ├── web/                       browser UI (UI page, bridge, rich editor)
        ├── addin/                     Office.js task pane + manifest template + icons
        └── client/                    browser extension, native host, helper, packaging
```

## Install

```bash
pip install outlook-multichannel            # core only (zero dependencies)
pip install "outlook-multichannel[django]"  # + Django adapter
pip install "outlook-multichannel[flask]"   # + Flask adapter
pip install "outlook-multichannel[fastapi]" # + FastAPI adapter (needs python-multipart)
pip install "outlook-multichannel[oauth]"   # + msal/cryptography for OAuth2
pip install "outlook-multichannel[ews]"     # + exchangelib for EWS
pip install "outlook-multichannel[all]"     # everything
```

The core package needs no framework. Only import the adapter you use.

## Quick start

All adapters expose the same API under a configurable prefix
(default `/api/outlook`) and serve the bundled UI at `<prefix>/ui/` and the
Office.js task pane at `<prefix>/addin/`.

### Django

```python
# settings.py
INSTALLED_APPS = [
    # ...
    "outlook_multichannel.integrations.django",
]
OUTLOOK_MULTICHANNEL = {"outbox_dir": BASE_DIR / "outbox"}

# urls.py
from django.urls import include, path

urlpatterns = [
    path("api/outlook/", include("outlook_multichannel.integrations.django.urls")),
]
```

```bash
python manage.py migrate
python manage.py runserver 127.0.0.1:8000
# http://127.0.0.1:8000/api/outlook/ui/
```

### Flask

```python
from flask import Flask
from outlook_multichannel import MailService, SqliteMailStore
from outlook_multichannel.integrations.flask import create_blueprint

app = Flask(__name__)
service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
app.register_blueprint(create_blueprint(service))
```

### FastAPI

```python
from fastapi import FastAPI
from outlook_multichannel import MailService, SqliteMailStore
from outlook_multichannel.integrations.fastapi import create_router

app = FastAPI()
service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
app.include_router(create_router(service))
```

Runnable projects for each are in [`examples/`](examples/).

## Bring your own backend

`MailService` only needs a store implementing two small protocols from
`outlook_multichannel.storage`:

- `MailStore` - jobs, attachments, inline images
- `TokenStore` - encrypted OAuth refresh tokens

Use the built-in `SqliteMailStore` (zero dependencies) or `MemoryMailStore`
(tests) as-is, or implement the protocols on your existing database, ORM or
object storage. The framework adapters only translate HTTP <-> `MailService`.

## Configuration

Everything is optional; defaults keep the app usable out of the box.

| Variable | Purpose |
| --- | --- |
| `MAIL_TRANSPORT` | Server channel: empty = dry-run `.eml`, `smtp`, `ews` |
| `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_OAUTH_TOKEN` / `SMTP_PASSWORD`, `MAIL_FROM` | SMTP submission |
| `SMTP_USE_SSL`, `SMTP_USE_TLS`, `SMTP_TIMEOUT` | SMTP connection options |
| `IMAP_HOST`, `IMAP_PORT`, `IMAP_USER`, `IMAP_OAUTH_TOKEN` / `IMAP_PASSWORD` | Subject->Message-ID lookup for replies |
| `EWS_EMAIL`, `EWS_ACCESS_TOKEN` or `EWS_SERVER`, `EWS_USERNAME`, `EWS_PASSWORD` | EWS transport |
| `OAUTH_CLIENT_ID`, `OAUTH_CLIENT_SECRET`, `TENANT_ID` | OAuth2 app registration (server channel) |
| `MAIL_TOKEN_KEY` | Fernet key that encrypts stored refresh tokens |
| `OUTBOX_DIR` | Dry-run `.eml` folder (Django default: `MEDIA_ROOT/outbox`) |
| `OUTLOOK_HELPER_ALLOWED_ORIGINS` | CORS allowlist for the local helper (client side) |

## Client-side channels

The `client` and `addin` channels need assets that run outside the web server:

- `assets/web/` - UI page, bridge JS, rich HTML editor (served by the adapters)
- `assets/addin/` - Office.js task pane, manifest template, icons (served by the adapters)
- `assets/client/` - browser extension, native messaging host, background helper and
  the Windows packaging/install scripts (distributed to client PCs, not served)

See [docs/ASSETS.md](docs/ASSETS.md) for the full picture and
[docs/INTEGRATION.md](docs/INTEGRATION.md) for deployment details.

## API at a glance

| Endpoint (under the prefix) | Method | Purpose |
| --- | --- | --- |
| `/health/` | GET | Reachability check |
| `/jobs/` | GET / POST | List jobs / create a job (multipart: fields + attachments + inline images) |
| `/jobs/<id>/payload/` | GET | JSON payload for client-side channels |
| `/jobs/<id>/result/` | POST | Client/add-in channel reports success/failure |
| `/jobs/<id>/send-server/` | POST | Execute via SMTP/EWS/dry-run |
| `/jobs/<id>/attachments/<att>/` | GET | Download an attachment |
| `/jobs/<id>/inline-images/<img>/` | GET | Download an inline (CID) image |
| `/addin-jobs/` | GET | Recent add-in jobs for the task pane |
| `/oauth/start/<flow>/` | GET | Begin OAuth for `smtp`, `imap` or `ews` |
| `/oauth/callback/` | GET | OAuth redirect handler |
| `/oauth/tokens/` | GET | Connected mailboxes |
| `/ui/`, `/addin/` | GET | Bundled reference UI and Office.js task pane |
| `/assets/<path>` | GET | Bundled web/add-in assets |

Full request/response details: [docs/API.md](docs/API.md).

## Tests

```bash
python -m unittest discover -s tests
```

Adapter tests are skipped automatically when the framework is not installed.

## Notes

- The API views are CSRF-exempt to keep the demo simple; add authentication and
  CSRF protection before exposing them publicly (see `docs/INTEGRATION.md`).
- The packaged Windows client exes are unsigned; see `assets/client/packaging/CLIENT_README.md`.
- No Microsoft Graph anywhere: server mail uses SMTP/IMAP/EWS, clients use Outlook COM or Office.js.
