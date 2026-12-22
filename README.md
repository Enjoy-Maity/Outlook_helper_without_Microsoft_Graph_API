# Outlook Helper without Microsoft Graph

Create, draft, send and reply to Outlook mail from web applications **without the
Microsoft Graph API** - using Outlook COM, Office.js, or SMTP/EWS instead.

This repository contains a complete multi-channel implementation, a reusable
Python package, and the browser/desktop client components needed to talk to a
user's own Outlook.

## Three channels, one API

| Channel | How it reaches Outlook | Runs on |
| --- | --- | --- |
| `client` | Browser extension + native messaging host, or a local background helper (`127.0.0.1:8765`) -> Outlook COM | The user's Windows PC with classic desktop Outlook |
| `addin` | Office.js task pane hosted by the web app and loaded inside Outlook | Outlook desktop/web |
| `server` | SMTP submission (OAuth2 or password) or EWS via `exchangelib`; dry-run `.eml` by default | The web server |

All channels share the same job model, file uploads (attachments + inline CID
images) and JSON API - including rich HTML bodies with tables, remote images and
locally embedded images.

## Repository layout

```
.
├── outlook_multichannel_demo/
│   ├── README.md                     full multichannel guide (start here)
│   ├── server/                       Django demo app (API, HTML editor, OAuth2 flow)
│   ├── outlook_multichannel/         reusable framework-neutral package
│   │   ├── README.md
│   │   ├── docs/                     INTEGRATION.md, API.md, ASSETS.md
│   │   ├── examples/                 minimal Django / Flask / FastAPI projects
│   │   ├── tests/                    46 unittests (core + all adapters)
│   │   └── src/outlook_multichannel/
│   ├── client_extension/             browser extension, native host, helper, packaging
│   └── outlook_addin/                Office.js add-in manifest
├── outlook_draft_demo/               earlier draft-only prototype
├── src/testing_scraps/               workspace tooling package
└── pyproject.toml
```

## Quick start

### Run the Django demo

```powershell
cd outlook_multichannel_demo\server
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python manage.py migrate
python manage.py runserver 127.0.0.1:8000
```

Open <http://127.0.0.1:8000/> and pick a channel. The server channel writes an
`.eml` into `media/outbox/` by default; set `MAIL_TRANSPORT=smtp` or `ews` to
really send.

### Use the reusable package in your own app

```bash
pip install "outlook-multichannel[django]"   # or [flask] / [fastapi]
```

```python
from outlook_multichannel import MailService, SqliteMailStore
from outlook_multichannel.integrations.flask import create_blueprint

service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
app.register_blueprint(create_blueprint(service))
```

See [`outlook_multichannel_demo/outlook_multichannel/README.md`](outlook_multichannel_demo/outlook_multichannel/README.md)
for the full package guide and
[`docs/INTEGRATION.md`](outlook_multichannel_demo/outlook_multichannel/docs/INTEGRATION.md)
for wiring details per framework.

## Client components

The `client` channel needs software on the user's Windows PC:

- **Browser extension** (`Outlook Native Bridge`, Chrome/Edge MV3) - bridges the web page to
  the native host via `window.postMessage` + native messaging.
- **Native messaging host** (`OutlookNativeHost.exe` / `native_host.py`) - performs the Outlook
  COM automation (draft, send, reply, attachments, inline images).
- **Background helper** (`OutlookHelper.exe` / `helper.py`) - loopback HTTP fallback for machines
  where browser policy blocks native messaging; starts at sign-in.

The Windows client package (unsigned exes + extension zip + per-user installer) is built with
`outlook_multichannel_demo/client_extension/packaging/build_package.py`; installation is described in
[`CLIENT_README.md`](outlook_multichannel_demo/client_extension/packaging/CLIENT_README.md).

## Requirements

- **Server**: Python 3.10+ (demo tested with 3.15 / Django 6.1.4). Optional extras:
  `msal` + `cryptography` for OAuth2, `exchangelib` for EWS, `django-extensions` +
  `werkzeug` + `pyOpenSSL` for local HTTPS.
- **Client PC**: Windows 10/11, classic desktop Outlook signed in, a Chromium-based
  browser. No admin rights or Python needed with the packaged client.
- **Add-in**: Outlook with custom add-ins allowed, HTTPS origin.

## Security notes

- The demo API is CSRF-exempt and unauthenticated for simplicity - add authentication
  and CSRF protection before exposing it publicly.
- The local helper listens on `127.0.0.1` only; restrict origins with
  `OUTLOOK_HELPER_ALLOWED_ORIGINS` in production.
- The packaged Windows exes are unsigned - SmartScreen/AV prompts are expected.

## License

MIT - see [`outlook_multichannel_demo/outlook_multichannel/LICENSE`](outlook_multichannel_demo/outlook_multichannel/LICENSE).
