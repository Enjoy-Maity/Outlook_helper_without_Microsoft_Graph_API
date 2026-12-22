# Outlook Native Bridge – Client Package

This package connects the **Outlook Multichannel Demo** Django page (channel **Client (Outlook COM)**) to the **classic desktop Outlook** installed on this Windows PC. It creates drafts, sends mail and replies **inside your own Outlook profile** using Outlook COM – no Microsoft Graph, no Exchange admin setup and no passwords stored.

It contains two prebuilt programs and the browser extension:

| File | What it is |
| --- | --- |
| `OutlookHelper.exe` | Background helper. Listens on `http://127.0.0.1:8765` and executes Outlook jobs over COM. **Starts automatically at sign-in.** |
| `OutlookNativeHost.exe` | Chrome/Edge native messaging host. Used for the fastest direct browser → Outlook path when browser policy allows it. |
| `OutlookNativeBridge-extension.zip` | The **Outlook Native Bridge** browser extension (Manifest V3), already extracted by the installer to `OutlookNativeBridge-extension\`. |
| `Install-OutlookBridge.cmd` / `.ps1` | Per-user installer (no administrator rights). |
| `Uninstall-OutlookBridge.cmd` / `.ps1` | Per-user uninstaller. |
| `README.md` | This guide. |

The package is self-contained: **the client PC does not need Python** (Python and `pywin32` are bundled inside the exes).

---

## 1. Requirements

On each client PC:

- **Windows 10 or Windows 11** (64-bit).
- **Classic desktop Outlook** (Microsoft 365 Apps / Office 2019/2021 desktop) installed, configured with the user's mailbox and **signed in at least once**. Outlook COM automation is **not** available in the "new Outlook" / web Outlook; switch back to classic Outlook if needed.
- A **Chromium-based browser**: Google Chrome, Microsoft Edge (or another Chromium browser such as Brave). The installer registers the native messaging host for Chrome and Edge under the current user; the local background helper works from any browser that can reach `127.0.0.1:8765`.
- The Django web app reachable from this PC (default `http://127.0.0.1:8000/` on the same machine, or the server URL your admin gives you). The page should be loaded from `http://127.0.0.1:<port>` / `http://localhost:<port>` so the extension content script can inject (the background helper fallback works regardless of the page origin).
- **No administrator rights** are required. Everything is installed under `%LOCALAPPDATA%\OutlookNativeBridge` and `HKCU` (current user registry).
- No open Outlook "first run" dialogs while using the bridge. The first automation may make Outlook ask for permission to access your mailbox data; accept it if you trust the tool.

Notes about company-managed PCs:

- The exes are **not code-signed**. Windows SmartScreen may show *"Windows protected your PC"* for the installer or a security product may quarantine `OutlookHelper.exe` / `OutlookNativeHost.exe`. If your organisation requires signed software, ask IT to allow-list the two exes or build/sign them internally (see section 8).
- Some organisations block per-user native messaging with the browser policy `NativeMessagingUserLevelHosts = 0`. In that case the extension cannot launch `OutlookNativeHost.exe`, but the page **automatically uses the background helper** instead – no extra configuration is needed.
- Some organisations block `127.0.0.1` in the browser, block unsigned exes, or forbid browser extensions entirely. Check with IT in that case.

---

## 2. Installation (client PC)

> Extract the **whole** release zip `OutlookNativeBridge-<version>.zip` first (e.g. to a temporary folder or the Desktop). Do not run the installer from inside the zip.

1. **Extract** `OutlookNativeBridge-<version>.zip`. You get a folder named `OutlookNativeBridge-<version>` containing the files listed above.
2. **Close** any open Outlook compose windows if practical (the installer stops old helper/native-host processes, not Outlook itself).
3. **Run `Install-OutlookBridge.cmd`** by double-clicking it.
   - Or from PowerShell:
     ```powershell
     powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OutlookBridge.ps1
     ```
   - If Windows SmartScreen appears, choose **More info → Run anyway** (only if your organisation allows unsigned internal tools).
4. The installer:
   - copies `OutlookHelper.exe`, `OutlookNativeHost.exe`, `Uninstall-OutlookBridge.ps1` and this README to `%LOCALAPPDATA%\OutlookNativeBridge\`;
   - extracts the extension to `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeBridge-extension\`;
   - registers `OutlookNativeHost.exe` as the native messaging host `com.example.outlook_draft_helper` for **Chrome** and **Edge** (current user, `HKCU`);
   - registers `OutlookHelper.exe --background` to **start automatically at sign-in** (`HKCU\Software\Microsoft\Windows\CurrentVersion\Run`, value `OutlookNativeBridgeHelper`);
   - starts the helper right away and waits until `http://127.0.0.1:8765/health` answers OK.
5. **Load the browser extension once** (Chrome/Edge require this for unpacked extensions):
   - Chrome: open `chrome://extensions` → enable **Developer mode** (top right) → **Load unpacked** → select
     `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeBridge-extension`
   - Edge: open `edge://extensions` → enable **Developer mode** → **Load unpacked** → select the same folder.
   - Optional: pin the **Outlook Native Bridge** icon. The extension has the fixed ID `acciccdpiddkkoehcmdcocajbffjnlec`.
   - Other Chromium browsers: open their extensions page and load the same unpacked folder. Even without the extension, the background helper still handles client-channel jobs on the Django page.
6. **Verify**:
   - Open `http://127.0.0.1:8765/health` in the browser – you should see
     `{"ok": true, "service": "outlook-local-helper", "version": "1.1.0", ...}`.
   - Open (or refresh) the Django page. The bridge status line should say either
     *“Extension bridge: detected. Local helper: running on 127.0.0.1:8765 (fallback ready).”* or
     *“Extension bridge: NOT detected, but the local helper is running … the client channel works through it.”*
   - Choose channel **Client (Outlook COM)**, fill in the mail and submit. A compose window should open in Outlook (for *create* / *reply*) or the mail is sent (for *send*). The job result is reported back on the Django page.

If you reinstall or update later, run the new installer again: it stops the running helper/native host, replaces the files and extension, and keeps the same startup registration.

### Installer options

`Install-OutlookBridge.ps1` accepts:

| Option | Effect |
| --- | --- |
| `-InstallDir "D:\Path"` | Install to a different folder (default `%LOCALAPPDATA%\OutlookNativeBridge`). |
| `-NoStartup` | Do not register the helper to start at sign-in. |
| `-NoStart` | Do not start the helper now / do not wait for `/health`. |
| `-NoNativeHost` | Skip the Chrome/Edge native messaging registration (use the background helper only). |
| `-OpenExtensionsPage` | Try to open `chrome://extensions` / `edge://extensions` after installing. |

Examples:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OutlookBridge.ps1 -InstallDir "D:\Tools\OutlookNativeBridge"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OutlookBridge.ps1 -NoNativeHost
```

The `.cmd` wrappers pass all arguments through, e.g. `Install-OutlookBridge.cmd -NoStartup`.

---

## 3. How the bridge works

```
Django page (channel "client")
   │
   ├─(1) extension present ──► content script ──► extension service worker
   │                                               └─ native messaging (stdio)
   │                                                   └─ OutlookNativeHost.exe
   │                                                       └─ Outlook COM (Outlook.exe)
   │
   └─(2) extension missing OR native messaging unavailable
        └─ HTTP POST http://127.0.0.1:8765/mail-task
             └─ OutlookHelper.exe (running in background since sign-in)
                  └─ Outlook COM (Outlook.exe)
```

- **Path 1 (extension + native host)** is tried first when the extension content script is detected on the page. `OutlookNativeHost.exe` is launched by the browser for each task, talks the native messaging protocol on stdin/stdout and exits after answering.
- **Path 2 (background helper)** is used automatically when the extension is not loaded on the page or when native messaging cannot start (host not registered, blocked by browser policy, etc.). The page probes `GET /health`; if the helper is running it sends the job to `POST /mail-task`. Both paths call the same Outlook COM code, so jobs behave identically.
- The helper listens **only on `127.0.0.1:8765`**. It stops itself if another helper instance is already running in the same Windows session (single-instance mutex).
- Path 2 fallback is **not** performed when Outlook itself reports a job error (to avoid executing a task twice); it is only used when the extension/native host could not be reached at all.
- Both routes work with all job types – create draft, send, and reply to a selected/open mail or a searched original – including HTML bodies, tables and inline (`cid:`) images.

### What the helper/extension needs from Outlook

- Outlook must be in the **same user session** as the helper (it is started at sign-in for the logged-in user).
- If Outlook is not running, the host starts it via COM (`Dispatch("Outlook.Application")`), which can take a little while on the first call. Tasks time out after ~140 seconds and return a readable error; a create/reply draft window that was opened stays open in Outlook.
- Outlook Object Model Guard may show a prompt the first time a program accesses address books or sends mail; allow it if you trust this tool. Sending can be blocked by an administrator's security settings.
- Temporary files downloaded for attachments/inline images are stored in `%TEMP%` and removed after each task; the Outlook item keeps its own copy of the attachments.

---

## 4. Automatic startup at sign-in

The installer registers one per-user startup entry:

| Registry location | Name | Value |
| --- | --- | --- |
| `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` | `OutlookNativeBridgeHelper` | `"C:\Users\<you>\AppData\Local\OutlookNativeBridge\OutlookHelper.exe" --background` |

- Windows starts `OutlookHelper.exe --background` hidden (the helper is built as a windowed program, so no console window appears) every time the user signs in.
- `--background` is a no-op marker flag kept for clarity; the helper always runs as a background HTTP service.
- The native host `OutlookNativeHost.exe` does **not** run permanently; the browser starts it on demand for each task. Only the helper is resident at all times.
- A single instance runs per Windows session. If the helper is already running, a second launch exits immediately.

Useful commands:

```powershell
# Check the helper is running and healthy
Invoke-WebRequest -UseBasicParsing http://127.0.0.1:8765/health

# Start it now (normally done automatically at sign-in / by installer)
Start-Process "$env:LOCALAPPDATA\OutlookNativeBridge\OutlookHelper.exe" -ArgumentList "--background" -WindowStyle Hidden

# Stop it (it will start again at next sign-in)
Get-Process OutlookHelper -ErrorAction SilentlyContinue | Stop-Process -Force

# Check the startup registration
Get-ItemProperty "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" -Name OutlookNativeBridgeHelper
```

To disable automatic startup without uninstalling, delete the `OutlookNativeBridgeHelper` value under `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` (or re-run the installer with `-NoStartup`), or use **Task Manager → Startup apps**.

---

## 5. Verification checklist

| Check | Expected |
| --- | --- |
| `http://127.0.0.1:8765/health` | `{"ok": true, "service": "outlook-local-helper", ...}` |
| `Get-Process OutlookHelper` | Helper process is running. |
| `Get-Process OutlookNativeHost` | Only appears briefly while a client job runs via path 1; usually absent. |
| `chrome://extensions` / `edge://extensions` | “Outlook Native Bridge” enabled, ID `acciccdpiddkkoehcmdcocajbffjnlec`. |
| Django page bridge status | Shows detected extension and/or local helper as OK. |
| Django form → channel **Client (Outlook COM)** → *create draft* | New draft window opens in Outlook with recipient/subject/body/attachments. |
| Django form → channel **Client (Outlook COM)** → *send* | Mail appears in Outlook Sent Items. |
| Reply target *current* | Replies to the mail currently open/selected in Outlook; new HTML body appears above the quoted original. |
| Reply target *search* | Finds the original by Message-ID or normalized subject + recency in Inbox/Sent/Drafts, then replies. |
| Logs | `%LOCALAPPDATA%\OutlookNativeBridge\helper.log` and `native_host.log` contain the task log lines. |

---

## 6. Logs and diagnostics

All logs are plain text under `%LOCALAPPDATA%\OutlookNativeBridge\` (or your custom `-InstallDir`):

- `helper.log` – background helper: startup, HTTP requests, `/health`/`/mail-task` outcomes and errors. Rotated automatically when it exceeds 2 MB (`helper.log.old`).
- `native_host.log` – native messaging host tasks when path 1 is used.
- Log locations can be overridden with the environment variables `OUTLOOK_HELPER_LOG_DIR` (helper directory) and `OUTLOOK_HOST_LOG_PATH` (native host log file).

Registry keys written by the installer:

```
HKCU\Software\Google\Chrome\NativeMessagingHosts\com.example.outlook_draft_helper
    (default) = <InstallDir>\com.example.outlook_draft_helper.json
HKCU\Software\Microsoft\Edge\NativeMessagingHosts\com.example.outlook_draft_helper
    (default) = <InstallDir>\com.example.outlook_draft_helper.json
HKCU\Software\Microsoft\Windows\CurrentVersion\Run
    OutlookNativeBridgeHelper = "<InstallDir>\OutlookHelper.exe" --background
```

The native host manifest `%LOCALAPPDATA%\OutlookNativeBridge\com.example.outlook_draft_helper.json` points at `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeHost.exe` and allows only the pinned extension origin `chrome-extension://acciccdpiddkkoehcmdcocajbffjnlec/`.

---

## 7. Troubleshooting

**“Extension bridge: NOT detected … local helper is running”**
The background helper works, so the client channel is usable. To enable the faster extension path, load the unpacked extension from `%LOCALAPPDATA%\OutlookNativeBridge\OutlookNativeBridge-extension` at `chrome://extensions` / `edge://extensions` with Developer mode on, then refresh the Django page. For Brave/other Chromium browsers, the extension can be loaded the same way, but native messaging registration may differ; the helper path still works.

**“Extension bridge: detected … Local helper is NOT running”**
Only relevant if native messaging later fails. Start the helper (`%LOCALAPPDATA%\OutlookNativeBridge\OutlookHelper.exe --background`) and check `helper.log`; verify the startup entry exists.

**Both bridge and helper missing**
1. Open `http://127.0.0.1:8765/health` directly. If it fails, start `OutlookHelper.exe` and check `helper.log`.
2. Check port 8765 is not occupied by another program:
   `Get-NetTCPConnection -LocalPort 8765 -ErrorAction SilentlyContinue`
   Only one helper per session can bind it. Stop the other process or reboot.
3. If the page is served from a **different PC** (not `127.0.0.1`), remember the helper binds to the client PC's own loopback only; the page's browser still calls its own `127.0.0.1:8765`, so the helper must be installed on the PC running the browser. Mixed HTTPS pages calling `http://127.0.0.1:8765` are allowed as a trustworthy origin in Chromium; if your browser policy blocks loopback requests, ask IT about `Local network access` / `Private Network Access` policies.

**Native messaging errors in the browser console**
- `Specified native messaging host not found`: registry keys missing or manifest path wrong. Re-run the installer (or check the two `NativeMessagingHosts` keys above).
- `Access to the native messaging host was disabled by the system administrator`: browser policy `NativeMessagingUserLevelHosts = 0` (or similar). This is expected on locked-down PCs – ignore it; the page falls back to the background helper automatically.
- Extension content script not injected: the page origin must match `http://127.0.0.1/*` or `http://localhost/*` in the extension manifest. If the Django page is served from another hostname/IP, either use the helper fallback or edit `manifest.json` → `content_scripts[0].matches` and reload the extension.

**No draft appears / “Outlook is not available”**
- Make sure **classic Outlook** (not new Outlook/web) is installed and the profile is signed in. Open Outlook manually once to complete first-run setup.
- The first COM call can take 10–30 seconds while Outlook starts; wait for the result. Check `native_host.log` / `helper.log` for the precise COM error.
- If Outlook shows a modal dialog, close it and retry.

**Sending triggers a prompt or fails**
Outlook's programmatic send guard may ask for confirmation; an Exchange/Outlook policy can also block programmatic sending. Creating drafts (compose) does not send mail and is the safest way to test.

**SmartScreen / antivirus blocks the installer or exes**
The package is unsigned. Use *More info → Run anyway* if allowed, ask IT to allow-list `%LOCALAPPDATA%\OutlookNativeBridge\OutlookHelper.exe` and `OutlookNativeHost.exe`, or use the source-mode setup (section 8) if Python is allowed on the PC.

**Installer fails with “Package file not found”**
You ran the script from inside the zip or copied only the `.ps1`. Extract the entire `OutlookNativeBridge-<version>.zip` first and keep the exes, extension zip and install scripts in the same folder.

**PowerShell execution policy error**
Use the `.cmd` launcher or run with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OutlookBridge.ps1`. If Group Policy blocks `Bypass`, use the `.cmd` or ask IT.

**Helper does not start at sign-in**
Check that `OutlookNativeBridgeHelper` exists in `HKCU\...\Run`, that the path exists, and that no security product removed/quarantined `OutlookHelper.exe`. Windows/Group Policy may disable `Run` entries for managed users.

---

## 8. Uninstall

Run `Uninstall-OutlookBridge.cmd` from the extracted package, or from the install folder run:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\OutlookNativeBridge\Uninstall-OutlookBridge.ps1"
```

The uninstaller:

1. stops `OutlookHelper.exe` and `OutlookNativeHost.exe`;
2. removes the `OutlookNativeBridgeHelper` startup value if it points into the install folder;
3. removes the Chrome/Edge native host registration if its manifest path points into the install folder;
4. deletes `%LOCALAPPDATA%\OutlookNativeBridge` (binaries, extension folder, logs) unless `-KeepFiles` is passed.

It does **not** remove the extension from Chrome/Edge. After uninstalling, open `chrome://extensions` / `edge://extensions` and remove **Outlook Native Bridge** manually, then refresh the Django page (the client channel will no longer work on this PC).

Options: `-InstallDir <path>` for custom installs, `-KeepFiles` to keep logs/binaries. Do not run `Uninstall-OutlookBridge.cmd` from inside the install folder itself – Windows keeps a running `.cmd` file open; use the extracted package's `.cmd` or the PowerShell command above.

---

## 9. For developers / administrators

### Rebuild the package from source

On a Windows machine with Python 3.10+ and network access to PyPI:

```powershell
# from the repository root (outlook_multichannel_demo\..)
uv pip install --python .venv\Scripts\python.exe pyinstaller
# or: .venv\Scripts\python.exe -m pip install pyinstaller

.venv\Scripts\python.exe outlook_multichannel_demo\client_extension\packaging\build_package.py
```

The build script runs PyInstaller twice (one-file windowed `OutlookHelper.exe`, one-file console `OutlookNativeHost.exe`), copies the installer/uninstaller scripts and this README, zips the extension into `OutlookNativeBridge-extension.zip`, and writes:

```
outlook_multichannel_demo\client_extension\dist\
├── OutlookNativeBridge-<version>\       ready-to-run folder
│   ├── OutlookHelper.exe
│   ├── OutlookNativeHost.exe
│   ├── OutlookNativeBridge-extension.zip
│   ├── OutlookNativeBridge-extension\   (created by installer at install time)
│   ├── Install-OutlookBridge.cmd / .ps1
│   ├── Uninstall-OutlookBridge.cmd / .ps1
│   └── README.md
├── OutlookNativeBridge-<version>.zip    everything zipped (give this to the client)
└── OutlookNativeBridge-extension.zip    standalone compressed extension
```

Build requirements: project `.venv` Python with `pywin32` and `PyInstaller` (`pyinstaller==6.22.3` was used for v1.1.0). `build_package.py` sets the hidden imports for pywin32 so the frozen exes can drive Outlook COM. No admin rights, no Python and no Visual C++ runtime download are needed on the client PC beyond what the PyInstaller bootloader already includes.

### Source-mode alternative (no packaging)

If you prefer not to use the packaged exes, the repository's source installers still work on a PC with Python + `pywin32`:

```powershell
cd outlook_multichannel_demo\client_extension\native_host
.\install.ps1 -PythonPath <path-to-python-with-pywin32>
# optional fallback helper (manual start):
python ..\local_helper\helper.py
```

### Security notes

- Helper binds only to `127.0.0.1:8765`; by default any web origin can call it (matching the original demo helper) so local pages on any port work. To restrict callers set the environment variable `OUTLOOK_HELPER_ALLOWED_ORIGINS` to a comma-separated allow-list (e.g. `http://127.0.0.1:8000,http://localhost:8000`) for the helper process (system environment variable or a wrapper script).
- The native messaging manifest only allows the pinned extension origin; other extensions cannot call `OutlookNativeHost.exe`.
- Jobs can create drafts, send mail and act on the logged-in Outlook profile. Only load the extension and install the helper on PCs where the user trusts the Django app and this tool.
- The package contains unsigned PyInstaller executables; code-sign them with your organisation's certificate before broad enterprise deployment if required by policy. You can also build an MSIX/Intune deployment around the same install script and files.
