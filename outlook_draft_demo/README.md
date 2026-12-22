# Outlook Draft Demo

Practical ways for a Django/web app to create **Outlook drafts** in the user's **desktop Outlook** on the client machine, **without Microsoft Graph**.

Two approaches are included:

| Approach | What the user installs | Use when |
|---|---|---|
| **A. Chrome/Edge extension + native host** (recommended) | The extension + a small native host (installed by `install.ps1`) | You want the "browser extension" experience, no localhost HTTP server |
| **B. Localhost HTTP helper** (original demo) | A Python helper that runs on the PC | Quick testing, or your Django page should call the helper directly |

Both end up doing the same thing: **Outlook COM automation (pywin32)** on the client PC → creates and displays a draft. Neither sends mail automatically.

---

## Approach A: Chrome/Edge extension + native host

> A browser extension **cannot** drive Outlook directly (browser sandbox). It uses **native messaging**: the extension talks to an installed native host process, which does the COM automation.

```
Extension UI  --native messaging-->  launcher exe  -->  python native_host.py  -->  Outlook COM
```

### Prerequisites
- Windows with desktop Outlook installed
- Python with **pywin32**: `python -m pip install pywin32`

### Install
1. In PowerShell:
   ```powershell
   cd outlook_draft_demo\native_host
   .\install.ps1
   # or, if pywin32 is in a specific interpreter:
   .\install.ps1 -PythonPath "C:\path\to\.venv\Scripts\python.exe"
   ```
   This compiles a tiny launcher exe, writes the host manifest and registers it for **Chrome and Edge** under `HKCU` (no admin needed).
2. Load the extension:
   - Chrome: `chrome://extensions` → enable **Developer mode** → **Load unpacked** → select `chrome_extension`
   - Edge: `edge://extensions` → enable **Developer mode** → **Load unpacked** → select `chrome_extension`
3. Click the extension icon → the compose UI opens in a tab.
4. Click **Test connection** first (`ping`), then fill the form and **Create draft in Outlook**.

The extension ID is pinned in `chrome_extension/manifest.json` (`key`) to:
`acciccdpiddkkoehcmdcocajbffjnlec`

### Uninstall
```powershell
cd outlook_draft_demo\native_host
.\uninstall.ps1
```
Then remove the extension from `chrome://extensions`.

### Notes
- `native_host.log` next to `native_host.py` captures host errors (stdout is reserved for the protocol).
- `install.ps1 -UseBat` writes a `.bat` launcher instead of the compiled exe (debugging fallback).
- Corporate policies may block unpacked extensions; enterprise distribution would need a signed CRX + policy-based force install.

---

## Approach B: Localhost HTTP helper

- `outlook_local_helper/helper.py` — local HTTP server on `http://127.0.0.1:8765` that creates Outlook drafts via COM.
- `django_sample/` — minimal Django app whose page calls the helper with `fetch()`.

### Run the helper (client machine)
```powershell
cd outlook_draft_demo\outlook_local_helper
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python helper.py
```
Health check: open `http://127.0.0.1:8765/health` in the browser.

### Run the Django sample
```powershell
cd outlook_draft_demo\django_sample
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python manage.py migrate
python manage.py runserver 127.0.0.1:8000
```
Open `http://127.0.0.1:8000/`.

### Constraints
- If Django is served over **HTTPS**, browsers may block calls to **HTTP localhost** (mixed content). Use HTTP for local testing.
- Corporate proxies/extensions can block browser→localhost calls even when `curl` works from a terminal.
- Expect possible Outlook automation/security prompts depending on policy.

---

## Limitation: “reply” to an existing message

Replying to a *specific existing email* from a standalone web UI is hard because the web page does not know which Outlook item the user means. Options:
- Let the user pick the message in a helper-provided list (the host enumerates recent items and keeps the Outlook IDs internally), or
- Move the workflow into an **Outlook add-in** (Office.js), where the current message context is available.

This demo only creates **new drafts**.
