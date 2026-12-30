# Outlook Bridge installer

One-click, per-user installer for the `client` channel (no admin rights):

```powershell
python installer\outlook_bridge_installer.py            # GUI: pick browsers, install
python installer\outlook_bridge_installer.py --silent   # unattended (IT/packaging)
python installer\outlook_bridge_installer.py --silent --dry-run
python installer\outlook_bridge_installer.py --silent --uninstall
```

What it does:

1. Copies the extension, native host and loopback helper to
   `%LOCALAPPDATA%\CRProcessAutomation\OutlookBridge`.
2. Registers the native messaging host
   (`com.example.outlook_draft_helper`) for each selected Chromium-based
   browser: Chrome, Edge, Brave, Vivaldi, Opera, Chromium.
3. Adds a per-user startup entry
   (`HKCU\Software\Microsoft\Windows\CurrentVersion\Run`, value
   `CRProcessAutomationOutlookHelper`) that runs the helper with
   `pythonw.exe` at sign-in, and starts it immediately.
4. Checks `http://127.0.0.1:8765/health` and opens the browsers' extension
   pages so you only have to enable Developer mode and "Load unpacked".

`installer_core.py` holds the logic (browser detection, registry, startup,
helper control); `outlook_bridge_installer.py` is the tkinter UI and the
`--silent` CLI.

Notes:

- The helper now trusts only loopback/private-network page origins unless
  `OUTLOOK_HELPER_ALLOWED_ORIGINS` is set.
- Loading the unpacked extension cannot be automated by browsers; the last
  step stays manual.
