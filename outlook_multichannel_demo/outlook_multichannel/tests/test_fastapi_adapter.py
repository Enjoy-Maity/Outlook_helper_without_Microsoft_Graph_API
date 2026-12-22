"""FastAPI adapter tests (skipped when FastAPI/httpx is not installed)."""
from __future__ import annotations

import base64
import tempfile
import unittest
from pathlib import Path

try:
    import fastapi  # noqa: F401
    import httpx  # noqa: F401
    import multipart  # noqa: F401
except ImportError:  # pragma: no cover
    fastapi = None

from outlook_multichannel import MailService, MemoryMailStore, ServerChannelConfig

PNG_1PX = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06"
    b"\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\xff\xff?\x00\x05"
    b"\xfe\x02\xfe\xdc\xccY\xe7\x00\x00\x00\x00IEND\xaeB`\x82"
)
PNG_DATA_URI = "data:image/png;base64," + base64.b64encode(PNG_1PX).decode()

API = "/api/outlook"


@unittest.skipUnless(fastapi, "FastAPI/httpx/python-multipart not installed")
class FastApiAdapterTests(unittest.TestCase):
    def setUp(self):
        from fastapi import FastAPI
        from fastapi.testclient import TestClient

        from outlook_multichannel.integrations.fastapi import create_router

        self.tmp = tempfile.TemporaryDirectory()
        self.service = MailService(
            MemoryMailStore(),
            server_config=ServerChannelConfig(outbox_dir=Path(self.tmp.name)),
        )
        app = FastAPI()
        app.include_router(create_router(self.service))
        self.client = TestClient(app)

    def tearDown(self):
        self.client.close()
        self.tmp.cleanup()

    def _create(self, **extra):
        data = {
            "channel": "client",
            "action": "create",
            "subject": "FastAPI job",
            "body": f'<p>Hi</p><img src="{PNG_DATA_URI}">',
            "body_is_html": "1",
        }
        data.update(extra)
        files = [("attachments", ("note.txt", b"attachment", "text/plain"))]
        return self.client.post(f"{API}/jobs/", data=data, files=files)

    def test_health(self):
        resp = self.client.get(f"{API}/health/")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.json(), {"ok": True, "service": "outlook-multichannel"})

    def test_create_payload_and_downloads(self):
        resp = self._create()
        self.assertEqual(resp.status_code, 200, resp.text[:500])
        data = resp.json()
        payload = data["payload"]
        self.assertTrue(payload["html"])
        self.assertEqual(payload["attachments"][0]["name"], "note.txt")
        att = self.client.get(payload["attachments"][0]["url"])
        self.assertEqual(att.status_code, 200)
        self.assertEqual(att.content, b"attachment")
        img = self.client.get(payload["inline_images"][0]["url"])
        self.assertEqual(img.content, PNG_1PX)
        again = self.client.get(f"{API}/jobs/{data['job_id']}/payload/")
        self.assertEqual(again.json()["job_id"], data["job_id"])

    def test_inline_upload_with_cid(self):
        resp = self.client.post(
            f"{API}/jobs/",
            data={
                "channel": "addin",
                "body": '<img src="cid:my-cid">',
                "body_is_html": "1",
                "inline_image_cids": "my-cid",
            },
            files=[("inline_images", ("pic.png", PNG_1PX, "image/png"))],
        )
        self.assertEqual(resp.status_code, 200, resp.text[:500])
        payload = resp.json()["payload"]
        self.assertEqual(payload["inline_images"][0]["content_id"], "my-cid")

    def test_result_and_list(self):
        job_id = self._create().json()["job_id"]
        res = self.client.post(f"{API}/jobs/{job_id}/result/", json={"ok": True, "response": {"x": 1}})
        self.assertEqual(res.json()["status"], "done")
        jobs = self.client.get(f"{API}/jobs/?limit=5").json()["jobs"]
        self.assertEqual(jobs[0]["id"], job_id)
        self.assertEqual(jobs[0]["status"], "done")

    def test_send_server_dry_run(self):
        job_id = self._create(channel="server", action="send").json()["job_id"]
        resp = self.client.post(f"{API}/jobs/{job_id}/send-server/")
        self.assertEqual(resp.status_code, 200, resp.text[:500])
        self.assertTrue(resp.json()["ok"])
        self.assertTrue((Path(self.tmp.name) / f"job_{job_id}.eml").is_file())

    def test_errors(self):
        self.assertEqual(self.client.post(f"{API}/jobs/", data={"channel": "fax"}).status_code, 400)
        self.assertEqual(self.client.get(f"{API}/jobs/999/payload/").status_code, 404)
        self.assertEqual(self.client.post(f"{API}/jobs/999/send-server/").status_code, 404)
        self.assertEqual(self.client.get(f"{API}/assets/web/nope.js").status_code, 404)
        self.assertEqual(self.client.get(f"{API}/assets/client/native_host/native_host.py").status_code, 404)

    def test_ui_addin_assets(self):
        ui = self.client.get(f"{API}/ui/")
        self.assertEqual(ui.status_code, 200)
        self.assertIn('content="/api/outlook"', ui.text)
        self.assertIn("/api/outlook/assets/web/app.js", ui.text)
        addin = self.client.get(f"{API}/addin/")
        self.assertIn("office.js", addin.text)
        js = self.client.get(f"{API}/assets/web/outlook-bridge.js")
        self.assertEqual(js.status_code, 200)
        self.assertIn("window.OutlookBridge", js.text)


if __name__ == "__main__":
    unittest.main()
