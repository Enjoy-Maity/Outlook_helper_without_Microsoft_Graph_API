"""Flask adapter tests (skipped when Flask is not installed)."""
from __future__ import annotations

import base64
import io
import json
import tempfile
import unittest
from pathlib import Path

try:
    import flask  # noqa: F401
except ImportError:  # pragma: no cover
    flask = None

from outlook_multichannel import MailService, MemoryMailStore, ServerChannelConfig

PNG_1PX = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06"
    b"\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\xff\xff?\x00\x05"
    b"\xfe\x02\xfe\xdc\xccY\xe7\x00\x00\x00\x00IEND\xaeB`\x82"
)
PNG_DATA_URI = "data:image/png;base64," + base64.b64encode(PNG_1PX).decode()

API = "/api/outlook"


@unittest.skipUnless(flask, "Flask is not installed")
class FlaskAdapterTests(unittest.TestCase):
    def setUp(self):
        from flask import Flask

        from outlook_multichannel.integrations.flask import create_blueprint

        self.tmp = tempfile.TemporaryDirectory()
        self.service = MailService(
            MemoryMailStore(),
            server_config=ServerChannelConfig(outbox_dir=Path(self.tmp.name)),
        )
        app = Flask(__name__)
        app.register_blueprint(create_blueprint(self.service))
        self.client = app.test_client()

    def tearDown(self):
        self.tmp.cleanup()

    def _create(self, **extra):
        data = {
            "channel": "client",
            "action": "create",
            "subject": "Flask job",
            "body": f'<p>Hi</p><img src="{PNG_DATA_URI}">',
            "body_is_html": "1",
            "attachments": (io.BytesIO(b"attachment"), "note.txt"),
        }
        data.update(extra)
        return self.client.post(f"{API}/jobs/", data=data, content_type="multipart/form-data")

    def test_health(self):
        resp = self.client.get(f"{API}/health/")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.get_json(), {"ok": True, "service": "outlook-multichannel"})

    def test_create_payload_and_downloads(self):
        resp = self._create()
        self.assertEqual(resp.status_code, 200, resp.data[:500])
        data = resp.get_json()
        payload = data["payload"]
        self.assertTrue(payload["html"])
        self.assertEqual(payload["attachments"][0]["name"], "note.txt")
        self.assertEqual(payload["attachments"][0]["size"], len(b"attachment"))
        att = self.client.get(payload["attachments"][0]["url"])
        self.assertEqual(att.status_code, 200)
        self.assertEqual(att.data, b"attachment")
        img = self.client.get(payload["inline_images"][0]["url"])
        self.assertEqual(img.data, PNG_1PX)
        again = self.client.get(f"{API}/jobs/{data['job_id']}/payload/")
        self.assertEqual(again.get_json()["job_id"], data["job_id"])

    def test_result_and_list(self):
        job_id = self._create().get_json()["job_id"]
        res = self.client.post(
            f"{API}/jobs/{job_id}/result/",
            data=json.dumps({"ok": False, "error": "nope"}),
            content_type="application/json",
        )
        self.assertEqual(res.get_json()["status"], "failed")
        jobs = self.client.get(f"{API}/jobs/").get_json()["jobs"]
        self.assertEqual(jobs[0]["status"], "failed")
        self.assertEqual(jobs[0]["error"], "nope")

    def test_send_server_dry_run(self):
        job_id = self._create(channel="server", action="send").get_json()["job_id"]
        resp = self.client.post(f"{API}/jobs/{job_id}/send-server/")
        self.assertEqual(resp.status_code, 200, resp.data[:500])
        self.assertTrue(resp.get_json()["ok"])
        self.assertTrue((Path(self.tmp.name) / f"job_{job_id}.eml").is_file())

    def test_errors(self):
        self.assertEqual(self.client.post(f"{API}/jobs/", data={"channel": "fax"}).status_code, 400)
        self.assertEqual(self.client.get(f"{API}/jobs/999/payload/").status_code, 404)
        self.assertEqual(self.client.post(f"{API}/jobs/999/send-server/").status_code, 404)
        self.assertEqual(self.client.get(f"{API}/assets/web/nope.js").status_code, 404)

    def test_ui_addin_assets(self):
        ui = self.client.get(f"{API}/ui/")
        self.assertIn(b'content="/api/outlook"', ui.data)
        self.assertIn(b"/api/outlook/assets/web/app.js", ui.data)
        addin = self.client.get(f"{API}/addin/")
        self.assertIn(b"office.js", addin.data)
        js = self.client.get(f"{API}/assets/web/outlook-bridge.js")
        self.assertEqual(js.status_code, 200)
        self.assertIn(b"window.OutlookBridge", js.data)


if __name__ == "__main__":
    unittest.main()
