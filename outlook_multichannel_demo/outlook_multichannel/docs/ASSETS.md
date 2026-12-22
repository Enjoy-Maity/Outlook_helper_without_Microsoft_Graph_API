# Assets: what runs where

The `assets` folder is package data, but the three groups have very different
lifecycles. This page demarcates them.

```
src/outlook_multichannel/assets/
├── web/        served by the web app (browser UI)
├── addin/      served by the web app (Office.js task pane + manifest)
└── client/     distributed to Windows client PCs (never served)
```

## `web/` - browser UI for the web application

| File | Purpose |
| --- | --- |
| `ui.html` | Reference page with the full job form (channels, HTML editor, reply options). `{{API_BASE}}` / `{{ASSET_BASE}}` are replaced at render time. |
| `outlook-bridge.js` | `window.OutlookBridge`: API calls, extension/helper delivery with safe fallback, result reporting. |
| `app.js` | Page logic for `ui.html` (status line, submit, job table, OAuth token list). |
| `rich-editor.js` | `window.OutlookHtmlEditor`: formatting, tables, image URL/file insertion, data-URI -> uploaded CID conversion on submit. |

The adapters render `ui.html` at `<prefix>/ui/` and serve every `web/` file at
`<prefix>/assets/web/<file>`.

## `addin/` - Office.js channel

| File | Purpose |
| --- | --- |
| `taskpane.html` | Task pane page (loads Office.js and `taskpane.js`). |
| `taskpane.js` | Loads add-in jobs, fills compose windows, opens reply forms, reports results. |
| `manifest.template.xml` | Add-in manifest with `{{ORIGIN}}`, `{{API_PREFIX}}`, `{{ADDIN_ID}}`, ... placeholders. |
| `icons/` | `icon16/32/80/128.png` referenced by the manifest. |

Render a manifest for your deployment:

```bash
python -m outlook_multichannel render-addin-manifest \
  --origin https://mail.example.com --out manifest.xml
```

or from Python: `render_addin_manifest("https://mail.example.com")`.
Sideload the manifest in Outlook (My add-ins -> Custom add-ins) after the app is
reachable over HTTPS (or `http://localhost` in development).

## `client/` - Windows client components for the `client` channel

These run on the user's machine, not in the browser, and are **not** exposed by
the HTTP asset endpoint. Export them with:

```bash
python -m outlook_multichannel export-client-assets --out ./client
```

| Folder | Contents |
| --- | --- |
| `extension/` | Chrome/Edge MV3 extension: content-script bridge (`content_bridge.js`), service worker (`background.js`), manifest, icons. Load as an unpacked extension. |
| `native_host/` | `native_host.py` - Outlook COM automation and native-messaging stdio host; source-mode `install.ps1`/`uninstall.ps1`. |
| `local_helper/` | `helper.py` - loopback HTTP helper (`127.0.0.1:8765`, `/health`, `/mail-task`). Fallback when native messaging is blocked. |
| `packaging/` | `build_package.py` (PyInstaller build of `OutlookHelper.exe` + `OutlookNativeHost.exe` and the release zip), installer/uninstaller PowerShell scripts, `CLIENT_README.md`, exe icon. |

The ready-made Windows client package (unsigned exes + extension zip + install
scripts) is built from a checkout with:

```bash
python client/packaging/build_package.py   # after export; needs pywin32 + PyInstaller
```

See `client/packaging/CLIENT_README.md` for the client installation guide
(requirements, startup-at-sign-in registration, logs, troubleshooting).

## Channel -> asset matrix

| Channel | Server-side assets | Client-side assets |
| --- | --- | --- |
| `client` | `web/` (page + bridge) | `client/extension`, `client/native_host`, `client/local_helper`, `client/packaging` |
| `addin` | `web/`, `addin/` | Outlook itself (Office.js host); manifest sideloaded |
| `server` | `web/` | none (SMTP/EWS from the server) |
