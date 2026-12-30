# Outlook Multichannel Demo

One Django application with three ways to create / draft / send / reply to Outlook mail **from the client machine or on the client's behalf without Microsoft Graph**:

| Channel | How it works | Where mail is created |
| --- | --- | --- |
| `client` | Django page → browser extension (content-script bridge) → native messaging → native host, **or** automatic fallback to the local background helper (`127.0.0.1:8765`) → Outlook COM | The user's classic desktop Outlook |
| `addin` | Django-hosted Office.js task pane inside Outlook | The user's Outlook (desktop/web) |
| `server` | Django sends directly: SMTP submission (OAuth2/password) or EWS via `exchangelib` | Server, as the user or a configured account |

Every channel shares the same Django models, file uploads and API.

```
outlook_multichannel_demo/
├── README.md                         this file
├── server/                           Django project (shared app for all channels)
│   ├── manage.py
│   ├── requirements.txt
│   ├── project/                      settings, urls
│   └── maildemo/                     models, views, mailers, API, templates, static
├── client_extension/                 channel "client"
│   ├── extension/                    Chrome/Edge MV3 extension (icons, content bridge, service worker)
│   ├── native_host/                  Python native messaging host + source install.ps1/uninstall.ps1
│   ├── local_helper/                 helper.py: loopback HTTP fallback (127.0.0.1:8765)
│   ├── installer/                    one-click per-user installer (GUI + --silent: browsers, startup, helper)
│   ├── packaging/                    build_package.py, installer/uninstaller scripts, CLIENT_README.md
│   └── dist/
│       ├── OutlookNativeBridge-1.1.0.zip          ready-to-give client package (helper exe + native host exe + extension zip + installers + README)
│       ├── OutlookNativeBridge-1.1.0/             same package, unpacked folder
│       └── OutlookNativeBridge-extension.zip      compressed/unpacked-loadable browser extension
└── outlook_addin/                    channel "addin"
    └── manifest.xml                  Office add-in manifest
```

## Requirements

### Server (Django app)

- Python 3.10+ with `pip` (tested with Python 3.15 and Django 6.1.4; `requirements.txt` asks for `Django>=4.2`).
- Optional server-channel extras, installed only if you use them: `exchangelib` (EWS), `msal` + `cryptography` (OAuth2 token flow), `django-extensions` + `werkzeug` + `pyOpenSSL` (local HTTPS for the add-in).
- Network access from the server for the channels you use: SMTP submission (587/465) and/or EWS, plus IMAP if server-side reply resolution is needed; or no mail network at all for the built-in dry-run `.eml` mode.
- For multi-user production: run behind a normal WSGI/ASGI server with HTTPS instead of `runserver` (see *Limitations / production notes*).

### Client PC (channel `client` – the packaged release needs no Python and no admin rights)

- **Windows 10 or 11 (64-bit)**.
- **Classic desktop Outlook** (Microsoft 365 Apps / Office 2019/2021) installed, a mail profile configured and the user **signed in once**. "New Outlook" / web Outlook does not expose Outlook COM and is not supported for this channel.
- A **Chromium-based browser**: Google Chrome or Microsoft Edge (installer registers native messaging for both), or another Chromium browser / the background helper fallback.
- The Django app reachable from the client PC (e.g. `http://127.0.0.1:8000/` on the same PC, or the deployed server URL).
- Outbound network only to the Django server; the helper listens on loopback `127.0.0.1:8765` only.
- No administrator rights: everything installs under `%LOCALAPPDATA%\OutlookNativeBridge` and `HKCU`.
- The release exes are **unsigned** – SmartScreen/antivirus may prompt; allow them if your organisation permits internal tools (or sign them with your own certificate / use source mode).
- Note: some managed PCs set browser policy `NativeMessagingUserLevelHosts = 0`. Native messaging is then blocked by the browser, but the packaged **background helper** (`OutlookHelper.exe`) is used automatically and the client channel still works.

### Channel `addin`

- Outlook desktop or Outlook on the web with custom add-ins allowed; the Django app reachable from Outlook. HTTPS (or `http://localhost` for development) and the `manifest.xml` edited to your origin.

### Channel `server`

- An account/tenant allowed to send: Exchange Online with OAuth2 (recommended) or SMTP AUTH enabled, or EWS access. No Microsoft Graph is used. See section 4 below.

---

## 1. Run the Django app (server)

```powershell
cd outlook_multichannel_demo\server
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python manage.py migrate
python manage.py runserver 127.0.0.1:8000
```

Open `http://127.0.0.1:8000/`. The form has a **channel** selector, supports attachments, and lets you switch the body between **Plain text** and **HTML** (rich editor with formatting, tables, remote image URLs and locally uploaded inline images). `GET /health` returns `{"ok": true}`.

API (all under `/api/`):

| Endpoint | Method | Purpose |
| --- | --- | --- |
| `/api/jobs/` | POST (multipart) | Create a job, upload attachments, get the payload |
| `/api/jobs/<id>/payload/` | GET | JSON payload for client-side channels |
| `/api/jobs/<id>/result/` | POST JSON | Client channel reports success/failure |
| `/api/jobs/<id>/send-server/` | POST | Execute the job server-side (SMTP/EWS/dry-run) |
| `/api/jobs/<id>/attachments/<att>/` | GET | Attachment download (used by the native host) |
| `/api/jobs/<id>/inline-images/<img>/` | GET | Inline (CID) image download (native host / add-in) |
| `/api/addin-jobs/` | GET | Recent add-in jobs for the task pane |

> CSRF protection is disabled on the API views to keep the demo simple; do not copy that into production.

## HTML body, tables and inline images

The main form has a **Body format** switch: *Plain text* (the existing textarea) or *HTML*.
HTML mode opens a contenteditable editor with:

- bold / italic / underline / strikethrough, headings (`H2`, `H3`, `P`) and bulleted / numbered lists;
- an **Insert table** control (rows/columns, header row, bordered cells);
- **Image URL** (inserts `<img src="https://...">`, kept as a remote image) and **Image file**
  (inserts a local image; the page reads it as a `data:` URI for preview, then on submit turns it
  into an uploaded `inline_images` multipart part and rewrites the HTML to `<img src="cid:...">`);
- **HTML source** to edit or paste raw HTML (tables, images, inline styles) directly.

For API callers: POST `/api/jobs/` with `body_is_html=1` (or `html=1`) and HTML in `body`.
Optional inline images can be uploaded as repeated `inline_images` files with matching repeated
`inline_image_cids` fields (the `src="cid:<content_id>"` values used in the HTML), or embedded in
the HTML as `data:image/...;base64,...` - the server extracts those into inline-image records
(up to 20 images, 8 MB each), rewrites `src` to `cid:<generated-id>` and keeps `body_is_html=True`.
The job JSON payload includes `"html": true|false` and
`"inline_images": [{"content_id", "name", "content_type", "url"}]`.

Channel behaviour:

- **client (Outlook COM)**: the native host / helper downloads inline images to a temp folder, sets
  `mail.HTMLBody` for create/send, and adds each inline image as an attachment with
  `PR_ATTACH_CONTENT_ID` (`0x3712001F`) and `PR_ATTACH_MIME_TAG` (`0x370E001F`) so Outlook
  renders `<img src="cid:...">`. For replies the HTML body is prepended above Outlook's quoted
  original (the quoted HTML is preserved). Regular attachments are still added normally.
- **addin (Office.js)**: compose mode calls `body.setAsync(html, { coercionType: Office.CoercionType.Html })`;
  before that, each `cid:` reference is fetched from Django's inline-image URL and replaced with a
  `data:` URI (remote image URLs are left untouched). Read mode passes the same HTML to
  `displayReplyForm({ htmlBody })` / `displayReplyAllForm`.
- **server (SMTP / EWS / dry-run)**: the MIME message becomes `multipart/mixed` →
  `multipart/alternative` (`text/plain` fallback generated from the HTML + `text/html`) with the
  inline images grouped into a `multipart/related` part (`Content-ID: <content_id>`, inline
  disposition), followed by regular attachments. On EWS the HTML body uses exchangelib's
  `HTMLBody` and inline images are attached best-effort with content-id/inline metadata.

---

## 2. Channel `client` – install the bridge on a client PC

The client files are already built under `outlook_multichannel_demo\client_extension\dist\`:

- **`OutlookNativeBridge-1.1.0.zip`** – give this single file to the client (21.6 MB). It contains `OutlookHelper.exe`, `OutlookNativeHost.exe`, the compressed extension `OutlookNativeBridge-extension.zip`, `Install-OutlookBridge.cmd/.ps1`, `Uninstall-OutlookBridge.cmd/.ps1` and a full client `README.md` (same as `client_extension\packaging\CLIENT_README.md`).
- `OutlookNativeBridge-extension.zip` – the compressed browser extension on its own.

The packaged exes are self-contained: **the client does not need Python or admin rights**.

### 2.1 Client installation steps

1. **Copy `OutlookNativeBridge-1.1.0.zip`** to the client PC and **extract it completely** to a folder (e.g. Desktop). Do not run the installer from inside the zip.
2. Make sure **classic Outlook has been opened and signed in** at least once on that PC.
3. **Run `Install-OutlookBridge.cmd`** from the extracted `OutlookNativeBridge-1.1.0` folder (double-click; if SmartScreen appears choose *More info → Run anyway* only if allowed by your organisation).
   Or, from a source checkout, run the Python installer
   (`python client_extension\installer\outlook_bridge_installer.py`): it detects
   Chrome-based browsers, registers the native host for each selected one,
   starts the helper now and at sign-in, and opens the extension pages.
   Or from PowerShell:
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OutlookBridge.ps1
   ```
   The installer:
   - stops any old `OutlookHelper` / `OutlookNativeHost` processes;
   - copies `OutlookHelper.exe`, `OutlookNativeHost.exe`, `Uninstall-OutlookBridge.ps1` and `README.md` to `%LOCALAPPDATA%\OutlookNativeBridge\`;
   - extracts the extension to `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeBridge-extension\`;
   - writes `%LOCALAPPDATA%\OutlookNativeBridge\com.example.outlook_draft_helper.json` and registers the native host `com.example.outlook_draft_helper` for Chrome and Edge under `HKCU`;
   - registers **automatic startup at sign-in**: `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`, value `OutlookNativeBridgeHelper` = `"<InstallDir>\OutlookHelper.exe" --background`;
   - starts the helper now and waits until `http://127.0.0.1:8765/health` answers OK.
4. **Load the browser extension once** (unpacked extensions must be loaded manually in Chrome/Edge):
   - Chrome: open `chrome://extensions` → enable **Developer mode** → **Load unpacked** → select
     `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeBridge-extension`
   - Edge: open `edge://extensions` → enable **Developer mode** → **Load unpacked** → select the same folder.
   - The extension has the pinned ID `acciccdpiddkkoehcmdcocajbffjnlec`. Its content script matches any port on `http://127.0.0.1/*` and `http://localhost/*` (HTTP or HTTPS).
5. **Verify**:
   - Open `http://127.0.0.1:8765/health` in the browser: expect
     `{"ok": true, "service": "outlook-local-helper", "version": "1.1.0", ...}`.
   - Open/refresh the Django page. The bridge status line should show the extension detected and/or the local helper running.
   - Choose channel **Client (Outlook COM)**, submit a mail and check the result in Outlook / on the page.

That is all the client has to do. Re-running a newer installer stops old processes, replaces the binaries/extension and keeps the same startup registration. Full client instructions, troubleshooting, logs and options are in [`client_extension/packaging/CLIENT_README.md`](client_extension/packaging/CLIENT_README.md) (copied into the package as `README.md`).

### 2.2 What happens at startup (automatic background helper)

- `OutlookHelper.exe` is a **windowed** (no console window) self-contained exe that listens on `http://127.0.0.1:8765` and speaks to Outlook over COM.
- Windows launches it hidden at every user sign-in from the `HKCU\...\Run\OutlookNativeBridgeHelper` entry above. The `--background` argument is an informational marker; the helper always runs as a background HTTP service.
- A per-session mutex prevents duplicate instances: starting it again exits silently (logged).
- The helper exposes:
  - `GET /health` → `{"ok": true, "service": "outlook-local-helper", "version": "1.1.0", "port": 8765, "pid": ...}`
  - `POST /mail-task` → same JSON payload/response as the native messaging host.
- The **native host** (`OutlookNativeHost.exe`) is not resident: the browser starts it per task only when path 1 works.
- Logs are written next to the installed exe: `%LOCALAPPDATA%\OutlookNativeBridge\helper.log` and `native_host.log`.
- Optional CORS allow-list: set `OUTLOOK_HELPER_ALLOWED_ORIGINS` (comma-separated origins) for the helper process; unset means any origin is accepted (local demo behaviour).

Installer options: `-InstallDir <path>`, `-NoStartup`, `-NoStart`, `-NoNativeHost`, `-OpenExtensionsPage` (see the package README). Uninstall with `Uninstall-OutlookBridge.cmd` from the extracted package (or run the installed `Uninstall-OutlookBridge.ps1` with `powershell -ExecutionPolicy Bypass -File ...`), then remove the extension in `chrome://extensions` / `edge://extensions`.

### 2.3 How the page chooses the route

1. **Extension + native messaging (fast path)**: page → `content_bridge.js` → `background.js` → `chrome.runtime.sendNativeMessage("com.example.outlook_draft_helper", payload)` → `OutlookNativeHost.exe` (stdio, 4-byte length-prefixed JSON) → Outlook COM.
2. **Background helper (automatic fallback)**: when the extension is not present on the page or the bridge/native host cannot be reached (not registered, blocked by browser policy such as `NativeMessagingUserLevelHosts=0`, extension context gone), the page probes `/health` and sends the same payload to `POST http://127.0.0.1:8765/mail-task`.
   - A real job error returned by the native host (e.g. Outlook refused) is **not** retried through the helper, so a mail action is never executed twice.
   - With a locked-down browser where native messaging is blocked, the extension still shows as detected, its call fails as “bridge unavailable”, and the helper handles the job automatically.

### 2.4 Client-side behaviour notes

- `create` opens a draft compose window in Outlook; `send` calls `MailItem.Send()` (Outlook's programmatic-send guard may prompt); `reply` uses Outlook's own `Reply()` / `ReplyAll()` so quoting and threading stay intact, then applies optional subject/body/attachments and recipient rules.
- `reply_target=current` replies to the mail currently selected/open in Outlook. With `reply_target=search` it searches the default Inbox (+ subfolders), Sent Items and Drafts (Deleted Items, Junk Email, Outbox and other system folders excluded; using the real `Store.GetDefaultFolder` roots): `reply_match=message_id` uses the `In-Reply-To` Message-ID (DASL `0x1035001F`), `reply_match=subject` uses subject + recency with the other method as fallback. Unsent drafts / discarded compose ghosts (`MSGFLAG_UNSENT` or sentinel `SentOn` year 4501) are skipped because Outlook's `Reply()` raises "Could not send the message." on them. If no original is found it returns a clear error and never silently creates a fresh mail.
- Subject matching (`subject_match`) strips `RE:`/`FW:`/`FWD:`/`AW:`/`SV:`/`VS:`/`ANTW:` prefixes (including `[n]`), case-folds and normalizes whitespace, then compares with `endswith` (default), `startswith`, `contains` or `exact`. Only messages received within `reply_within_days` are considered and the newest usable match is tried first; if Outlook refuses a candidate, the next newest matching candidate is tried. When all fail, the error names the candidate subject/folder and Outlook's description.
- Reply recipients (`recipient_mode`): `keep` ignores the form's To/Cc and fills To from the original sender (From) + original To, Cc from original Cc; `replace` uses form To merged with the original sender and form Cc; `add` combines original To/Cc with the form fields. The current user's own addresses (primary SMTP plus Exchange proxy aliases, from `CurrentUser` and `Session.Accounts`) are removed from To and Cc after resolving/parsing, addresses are deduplicated, and an empty To is allowed (e.g. a self-addressed original after removing yourself).
- The whole Outlook task runs in one COM worker thread (a COM object cannot be used across apartments), attaches to a running Outlook or starts it via COM, and reports a clear error if Outlook does not respond within 25 s (or the task does not finish within 140 s) instead of hanging the browser. The native host exits after each response; the displayed compose window stays open in Outlook.
- Attachments are downloaded from Django into a temp folder and added with `Attachments.Add()`; HTML inline images are downloaded the same way and tagged with the MAPI `PR_ATTACH_CONTENT_ID` / MIME tag properties; temp files are removed after each task.
- The page clears the attachment picker after each successful job creation (the file was already uploaded to Django) so the next submit never re-sends a stale `File` reference. If a form POST fails with `Failed to fetch`, the page checks `/health`: if Django answers, the browser could not upload the form (typically a selected file changed/was moved); otherwise it reports that Django is unreachable.
- The page shows a bridge status line: extension detected and/or local helper running on `127.0.0.1:8765`.

### 2.5 Build / rebuild the client package (developers)

From the repository root on Windows:

```powershell
# the project .venv must have pywin32 (for the host logic) and PyInstaller
uv pip install --python .venv\Scripts\python.exe pyinstaller
# or: .venv\Scripts\python.exe -m pip install pyinstaller

.venv\Scripts\python.exe outlook_multichannel_demo\client_extension\packaging\build_package.py
```

The script runs PyInstaller twice (`OutlookHelper.exe` windowed + `OutlookNativeHost.exe` console, both one-file with the PyInstaller icon and hidden pywin32 imports), stages the installers/README, zips the extension (`OutlookNativeBridge-extension.zip`) and zips the release folder to `client_extension\dist\OutlookNativeBridge-<version>.zip` (version taken from `extension/manifest.json`). It does not modify the repo outside `client_extension\dist`.

### 2.6 Source mode (no packaged exes)

For development PCs that already have Python + `pywin32`:

```powershell
python -m pip install pywin32
cd outlook_multichannel_demo\client_extension\native_host
.\install.ps1 -PythonPath <python-with-pywin32>   # per-user native host registration; optional -CompileExe
cd ..\..\server
python manage.py runserver 127.0.0.1:8000
```

Load the extension unpacked from `client_extension\extension` (`chrome://extensions` → Developer mode → Load unpacked), then choose **Client (Outlook COM)** on the page. Optional helper fallback: `python client_extension\local_helper\helper.py` (serves the same `/health` and `/mail-task` on `127.0.0.1:8765`; the edited Django page falls back to it automatically when the extension/native host cannot be reached). `install.ps1` writes `run_host.bat` as the launcher by default (Chromium launches non-`.exe` hosts through `cmd.exe`, avoiding endpoint security blocking freshly compiled unsigned exes) and points `com.example.outlook_draft_helper.json` at it; `-CompileExe` compiles a launcher exe; `-Machine` registers for all users (elevated PowerShell). `native_host\uninstall.ps1` removes the source registration.

---

## 3. Channel `addin` – Office.js task pane

1. Make the Django app reachable from Outlook. Office add-ins expect HTTPS; `http://localhost` usually works for development on the desktop client. Replace every `https://localhost:8443` in `outlook_addin/manifest.xml` with your origin (e.g. `http://localhost:8000` or an HTTPS tunnel).
2. If you need HTTPS locally: `pip install django-extensions werkzeug pyOpenSSL` then
   `python manage.py runserver_plus 0.0.0.0:8443 --cert-file cert.crt` and trust the generated certificate.
3. Sideload the manifest in Outlook (classic desktop): **Get Add-ins → My add-ins → Add a custom add-in → Add from file…** → `outlook_addin/manifest.xml`. (Outlook on the web has the same dialog under *Manage add-ins*.)
4. Open the task pane from a message (read) or a compose window. The pane lists recent add-in jobs; load one, then:
   - compose mode → **Fill current compose window** (to/subject/body + attachments via `addFileAttachmentAsync`)
   - read mode → **Reply to current message** (`displayReplyForm`)

HTML jobs are written with `Office.CoercionType.Html`; `cid:` inline images are fetched from Django and embedded as `data:` URIs because Office.js cannot reference server-hosted CID parts directly. Remote `http(s)` image URLs stay remote and need to be reachable from Outlook.

Limitations: Office.js does not let the add-in press Send – the user reviews and sends. Attachment APIs need the file URLs to be reachable from Outlook (HTTPS in the web client). The add-in path for HTML bodies / inline images was checked for syntax and payload shape only (no sideloaded Outlook add-in host was available for a live test).

## 4. Channel `server` – SMTP or EWS (no Graph)

By default it is a **dry run**: the fully built MIME message (with HTML/tables/inline images, attachments and `In-Reply-To`/`References` for replies) is written to `server/media/outbox/job_<id>.eml`. An HTML job produces `multipart/alternative` (auto-generated plain-text fallback + `text/html`), with `cid:` images inside a `multipart/related` part with `Content-ID` headers; regular attachments follow in `multipart/mixed`.

Real sending via environment variables:

```powershell
# SMTP submission (Exchange Online supports SMTP AUTH with OAuth2)
$env:MAIL_TRANSPORT="smtp"
$env:SMTP_HOST="smtp.office365.com"; $env:SMTP_PORT="587"
$env:SMTP_USER="user@example.com"
$env:SMTP_OAUTH_TOKEN="<token for https://outlook.office.com/SMTP.Send>"
# or, on-prem/dev only: $env:SMTP_PASSWORD="..."
$env:MAIL_FROM="user@example.com"
# TLS switches: SMTP_USE_TLS (default on for 587), SMTP_USE_SSL (default on for 465)

# EWS (exchangelib - pip install exchangelib)
$env:MAIL_TRANSPORT="ews"
$env:EWS_EMAIL="user@example.com"; $env:EWS_ACCESS_TOKEN="<token>"
# or $env:EWS_SERVER="..."; $env:EWS_USERNAME="..."; $env:EWS_PASSWORD="..."
```

### OAuth handled by the Django backend (recommended for Exchange Online)

Password auth is effectively dead for Exchange Online: basic auth for EWS/IMAP is retired, MFA blocks plain passwords, and SMTP AUTH accepts a password only if the tenant explicitly enables it (on-prem Exchange/dev is different). Use OAuth2 instead - still no Graph:

1. **Entra ID app registration** → add delegated permissions on *Office 365 Exchange Online*: `SMTP.Send`, `IMAP.AccessAsUser.All`, `EWS.AccessAsUser.All` (only the ones you need), and a **Web redirect URI** `https://<your-host>/oauth/callback/`.
2. Set `OAUTH_CLIENT_ID`, `OAUTH_CLIENT_SECRET`, `TENANT_ID` and `MAIL_TOKEN_KEY`
   (`python -c "from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())"`).
3. `pip install msal cryptography`.
4. Open the app and click **Connect SMTP / IMAP / EWS**: the user signs in and consents once; Django stores the encrypted refresh token per mailbox (`MailOAuthToken`). The mailers mint access tokens on demand (an explicit env token still wins).

The admin may need to grant consent, and Conditional Access or "SMTP AUTH disabled" policies can still block sending per tenant.

### Reply matching by subject + recency

`MailJob.reply_match` (`message_id` | `subject`), `subject_match` (`endswith` default, `startswith`, `contains`, `exact`) and `reply_within_days` control how a reply finds its original:

- **client / native host / helper**: `reply_target=current` replies to the mail currently selected or open in Outlook. With `reply_target=search` it searches the default Inbox (+subfolders), Sent Items and Drafts (Deleted Items/Junk/system folders excluded), strips `RE:`/`FW:`/`AW:`… prefixes, keeps only messages received within N days, skips unsent drafts/ghosts, compares subjects case-insensitively with the selected `subject_match` mode, and tries the newest usable matches in order. Then Outlook's `Reply()`/`ReplyAll()` is used, and recipients are built/cleaned as described in section 2.
- **server / EWS**: same normalized-subject matching (`subject_match`) in the Inbox within N days: `subject__icontains` prefilter on the normalized query, then `subject_matches` on up to 25 newest candidates; replies to the newest match.
- **server / SMTP**: resolves the original `Message-ID` through IMAP (`IMAP_HOST`, `IMAP_USER`, `IMAP_OAUTH_TOKEN`/`IMAP_PASSWORD`, subject search using the same `subject_match` mode) and sets `In-Reply-To`/`References`.

`server` is the only channel that works headless and for many users in parallel.

## Verification status

Verified in this repo:

- Django `migrate`, `check`, `makemigrations --check --dry-run`; `py_compile` / `node --check` for Python/JS.
- **HTML body + inline images**: browser UI → client channel COM drafts and replies (table, remote URL, local PNG uploaded and rewritten to `cid:`; Outlook inspector showed `HTMLBody`, table, `cid:` image, inline attachment with `PR_ATTACH_CONTENT_ID`/MIME tag); server dry-run `.eml` structure (`multipart/mixed` → `multipart/alternative` → `text/plain` + `multipart/related` with `text/html` + `image/png` having `Content-ID`; attachment); inline-image download API and add-in payload shape.
- **Packaged client release** (`OutlookNativeBridge-1.1.0`): built exes; frozen `OutlookNativeHost.exe` answered a native-messaging `ping`; installer (both `.ps1` and `.cmd`) installed to a test folder, extracted the extension, wrote the native host manifest, registered Chrome/Edge native messaging, registered the HKCU Run startup value, started `OutlookHelper.exe` and passed `/health`; CORS preflight + `POST /mail-task` ping worked; single-instance mutex rejected a second helper; frozen `OutlookHelper.exe` created an Outlook draft end-to-end over COM (draft discarded afterwards); uninstaller stopped processes, removed the startup value/registrations (when pointing into the install folder) and deleted the folder.
- **Client source mode** and server **SMTP** transport were tested earlier (local fake SMTP with password/XOAUTH2 and attachment).

Not live-tested here: Exchange Online SMTP/EWS/OAuth (needs tenant credentials), and a sideloaded Outlook add-in host (syntax/payload/static checks only).

## Limitations / production notes

- `client` requires Windows + classic desktop Outlook; `addin` depends on Outlook client capabilities; `server` needs tenant permissions (SMTP AUTH enabled, or EWS available – Microsoft has been deprecating EWS, verify for your tenant).
- Reply threading: `client`/`addin` act on the user's real Outlook items; `server` relies on the `In-Reply-To` Message-ID you provide.
- Multi-user: the Django app is stateless per request; each client has its own installed extension/helper package. For server-side sending, store per-user OAuth tokens (encrypted) or use an Exchange service account with Send-As.
- The packaged exes are unsigned PyInstaller one-file binaries and the extension is loaded unpacked. For broad enterprise rollout, sign the exes and deploy the extension via your browser policy (or load it unpacked once per profile as documented); consider code-signing the installer scripts/binaries and testing against your endpoint security tooling in advance.
- Via the Django config, `DATA_UPLOAD_MAX_MEMORY_SIZE` is raised to 25 MB so HTML inline image uploads work; adjust together with the web server's upload limit if you expect larger mails/sets.
