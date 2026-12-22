"""Django adapter tests. Run with: python -m unittest discover -s tests"""
from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

import django
from django.conf import settings

_TMP = tempfile.mkdtemp(prefix="om-django-")

if not settings.configured:
    settings.configure(
        DEBUG=True,
        SECRET_KEY="test-only",
        ALLOWED_HOSTS=["testserver", "localhost", "127.0.0.1"],
        INSTALLED_APPS=[
            "django.contrib.contenttypes",
            "outlook_multichannel.integrations.django",
        ],
        DATABASES={
            "default": {
                "ENGINE": "django.db.backends.sqlite3",
                "NAME": str(Path(_TMP) / "test.sqlite3"),
            }
        },
        MIDDLEWARE=[],
        ROOT_URLCONF=__name__,
        TEMPLATES=[],
        MEDIA_ROOT=str(Path(_TMP) / "media"),
        USE_TZ=True,
        DEFAULT_AUTO_FIELD="django.db.models.BigAutoField",
        OUTLOOK_MULTICHANNEL={"outbox_dir": str(Path(_TMP) / "outbox")},
    )
    django.setup()

from django.core.management import call_command  # noqa: E402
from django.test import Client  # noqa: E402
from django.urls import include, path  # noqa: E402

call_command("migrate", verbosity=0, interactive=False)

urlpatterns = [
    path("api/outlook/", include("outlook_multichannel.integrations.django.urls")),
]

PNG_1PX = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06"
    b"\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\xff\xff?\x00\x05"
    b"\xfe\x02\xfe\xdc\xccY\xe7\x00\x00\x00\x00IEND\xaeB`\x82"
)
PNG_DATA_URI = "data:image/png;base64," + __import__("base64").b64encode(PNG_1PX).decode()

API = "/api/outlook"


class DjangoAdapterTests(unittest.TestCase):
    def setUp(self):
        from django.core.files.uploadedfile import SimpleUploadedFile

        self.SimpleUploadedFile = SimpleUploadedFile
        self.client = Client()
        from outlook_multichannel.integrations.django.models import OutlookJob

        OutlookJob.objects.all().delete()

    def _create(self, **extra):
        data = {
            "channel": "client",
            "action": "create",
            "subject": "Django job",
            "body": f'<p>Hi</p><img src="{PNG_DATA_URI}">',
            "body_is_html": "1",
        }
        data.update(extra)
        data.setdefault(
            "attachments",
            self.SimpleUploadedFile("note.txt", b"attachment", content_type="text/plain"),
        )
        return self.client.post(f"{API}/jobs/", data)

    def test_health(self):
        resp = self.client.get(f"{API}/health/")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(json.loads(resp.content)["ok"], True)

    def test_create_payload_and_files(self):
        resp = self._create()
        self.assertEqual(resp.status_code, 200, resp.content[:500])
        data = json.loads(resp.content)
        job_id = data["job_id"]
        payload = data["payload"]
        self.assertTrue(payload["html"])
        self.assertEqual(len(payload["inline_images"]), 1)
        self.assertEqual(payload["attachments"][0]["name"], "note.txt")
        # served URLs are absolute, file downloads work
        att_url = payload["attachments"][0]["url"]
        self.assertTrue(att_url.startswith("http://testserver"))
        dl = self.client.get(att_url)
        self.assertEqual(dl.status_code, 200)
        self.assertEqual(b"".join(dl.streaming_content), b"attachment")
        img = self.client.get(payload["inline_images"][0]["url"])
        self.assertEqual(img.status_code, 200)
        self.assertEqual(b"".join(img.streaming_content), PNG_1PX)
        # payload endpoint
        again = self.client.get(f"{API}/jobs/{job_id}/payload/")
        self.assertEqual(json.loads(again.content)["job_id"], job_id)
        # result reporting
        res = self.client.post(
            f"{API}/jobs/{job_id}/result/",
            data=json.dumps({"ok": True, "response": {"via": "test"}}),
            content_type="application/json",
        )
        self.assertEqual(json.loads(res.content)["status"], "done")

    def test_list_jobs(self):
        self._create()
        resp = self.client.get(f"{API}/jobs/?limit=5")
        jobs = json.loads(resp.content)["jobs"]
        self.assertEqual(len(jobs), 1)
        self.assertEqual(jobs[0]["channel"], "client")

    def test_send_server_dry_run(self):
        resp = self._create(channel="server", action="send")
        job_id = json.loads(resp.content)["job_id"]
        sent = self.client.post(f"{API}/jobs/{job_id}/send-server/")
        self.assertEqual(sent.status_code, 200, sent.content[:500])
        self.assertTrue(json.loads(sent.content)["ok"])
        self.assertTrue((Path(_TMP) / "outbox" / f"job_{job_id}.eml").is_file())

    def test_validation_error(self):
        resp = self.client.post(f"{API}/jobs/", {"channel": "fax"})
        self.assertEqual(resp.status_code, 400)

    def test_unknown_job(self):
        resp = self.client.get(f"{API}/jobs/9999/payload/")
        self.assertEqual(resp.status_code, 404)
        resp = self.client.post(f"{API}/jobs/9999/send-server/")
        self.assertEqual(resp.status_code, 404)

    def test_ui_addin_and_assets(self):
        ui = self.client.get(f"{API}/ui/")
        self.assertEqual(ui.status_code, 200)
        text = ui.content.decode("utf-8")
        self.assertIn('content="/api/outlook"', text)
        self.assertIn("/api/outlook/assets/web/outlook-bridge.js", text)
        addin = self.client.get(f"{API}/addin/")
        self.assertEqual(addin.status_code, 200)
        self.assertIn("office.js", addin.content.decode("utf-8"))
        js = self.client.get(f"{API}/assets/web/outlook-bridge.js")
        self.assertEqual(js.status_code, 200)
        self.assertIn("javascript", js["Content-Type"])
        missing = self.client.get(f"{API}/assets/web/nope.js")
        self.assertEqual(missing.status_code, 404)
        hidden = self.client.get(f"{API}/assets/client/native_host/native_host.py")
        self.assertEqual(hidden.status_code, 404)

    def test_addin_jobs(self):
        self._create(channel="addin")
        resp = self.client.get(f"{API}/addin-jobs/")
        jobs = json.loads(resp.content)["jobs"]
        self.assertEqual(len(jobs), 1)
        self.assertEqual(jobs[0]["subject"], "Django job")

    def test_oauth_tokens_empty(self):
        resp = self.client.get(f"{API}/oauth/tokens/")
        self.assertEqual(json.loads(resp.content), {"tokens": []})


if __name__ == "__main__":
    unittest.main()
