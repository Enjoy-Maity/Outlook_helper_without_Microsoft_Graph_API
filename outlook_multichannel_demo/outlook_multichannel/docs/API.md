# HTTP API contract

All endpoints are mounted under a configurable prefix (default `/api/outlook`).
The bundled UI uses this exact contract, so any backend implementation can be
driven by the same assets.

No authentication is implemented; add it in front of the routes.

## Health

`GET /health/` -> `200`

```json
{"ok": true, "service": "outlook-multichannel"}
```

## Jobs

### Create a job

`POST /jobs/` - `multipart/form-data`

| Field | Type | Default | Meaning |
| --- | --- | --- | --- |
| `channel` | `client` / `addin` / `server` | `client` | Delivery channel |
| `action` | `create` / `send` / `reply` | `create` | What to do |
| `to`, `cc`, `bcc` | text | empty | Recipients, `;` or `,` separated |
| `subject` | text | empty | Subject |
| `body` | text | empty | Plain text or HTML body |
| `body_is_html` (or `html`) | `1`/`0` | `0` | Treat body as HTML |
| `in_reply_to` | text | empty | Message-ID of the original mail |
| `reply_match` | `message_id` / `subject` | `message_id` | How to find the original |
| `subject_match` | `endswith` / `startswith` / `contains` / `exact` | `endswith` | Subject comparison |
| `reply_within_days` | int | `7` | Recency window for subject search |
| `reply_mode` | `reply` / `reply_all` | `reply` | Reply style |
| `recipient_mode` | `keep` / `replace` / `add` | `keep` | Recipient handling on reply |
| `reply_target` | `current` / `search` | `current` | Selected mail vs mailbox search |
| `attachments` | file (repeatable) | - | Regular attachments |
| `inline_images` | file (repeatable) | - | Images referenced by `cid:` in HTML |
| `inline_image_cids` | text (repeatable) | - | Content-ID matching each `inline_images` file |

Inline images can also be embedded directly in the HTML as
`data:image/...;base64,...` - the server extracts them (max 20 images, 8 MB each),
rewrites them to `cid:` and keeps `body_is_html = true`.

Response `200`:

```json
{
  "job_id": 12,
  "payload": {
    "job_id": 12,
    "action": "create",
    "to": "", "cc": "", "bcc": "",
    "subject": "Hello",
    "body": "<p>Hello</p><img src=\"cid:img-...@outlook-multichannel.local\">",
    "html": true,
    "inline_images": [{"content_id": "img-...", "name": "inline-1.png", "content_type": "image/png", "url": "http://host/api/outlook/jobs/12/inline-images/1/"}],
    "in_reply_to": "",
    "reply_match": "message_id",
    "subject_match": "endswith",
    "reply_within_days": 7,
    "reply_mode": "reply",
    "recipient_mode": "keep",
    "reply_target": "current",
    "attachments": [{"name": "report.pdf", "size": 1234, "url": "http://host/api/outlook/jobs/12/attachments/1/"}]
  }
}
```

Errors: `400 {"error": "Unknown channel: fax"}`.

### List jobs

`GET /jobs/?limit=10` -> `200 {"jobs": [{"id", "channel", "action", "subject", "to", "status", "error", "detail", "html", "created_at", "updated_at"}]}`

### Get payload

`GET /jobs/<id>/payload/` -> same `payload` object as above, `404` if missing.

### Report a result (client/add-in channels)

`POST /jobs/<id>/result/` - JSON

```json
{"ok": true, "response": {"any": "client response"}, "error": null}
```

or

```json
{"ok": false, "error": "Outlook not running"}
```

Response: `{"job_id": 12, "status": "done"}` (or `"failed"`).
The job's `detail` keeps the JSON response, `error` keeps the failure message.

### Execute server-side

`POST /jobs/<id>/send-server/` -> `200 {"ok": true, "detail": "Dry run: message written to ..."}`

On transport failure: `500 {"ok": false, "error": "..."}` and the job is marked failed.

### Files

- `GET /jobs/<id>/attachments/<att_id>/` -> file bytes (download disposition)
- `GET /jobs/<id>/inline-images/<img_id>/` -> image bytes (`inline`)

Both `404` when the file does not belong to the job.

## Add-in

`GET /addin-jobs/` -> `{"jobs": [{"id", "subject", "to", "action", "status", "html"}]}` (latest 20 add-in jobs).

## OAuth (server channel)

- `GET /oauth/start/<flow>/` (`smtp`, `imap`, `ews`) -> `302` to Microsoft login (or `503` with a hint when not configured).
- `GET /oauth/callback/?code=...&state=<flow>` -> stores the encrypted refresh token and redirects to the success target.
- `GET /oauth/tokens/` -> `{"tokens": [{"email", "flow", "updated_at"}]}`

## UI / add-in pages and assets

- `GET /ui/` -> reference web UI (HTML)
- `GET /addin/` -> Office.js task pane (HTML)
- `GET /assets/<path>` -> files under the package's `assets/web` and `assets/addin` only

## Calling it from the browser

`assets/web/outlook-bridge.js` implements the client side of this contract
(`window.OutlookBridge`): job creation, extension/helper delivery with safe
fallback, result reporting, server-channel sending, job listing. Configure it with:

```js
OutlookBridge.configure({ apiBase: "/api/outlook", helperUrl: "http://127.0.0.1:8765" });
```
