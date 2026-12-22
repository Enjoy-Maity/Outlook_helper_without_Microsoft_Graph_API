"""Core tests - framework-neutral logic. Run with: python -m unittest discover -s tests"""
from __future__ import annotations

import email
import json
import tempfile
import unittest
from email import policy
from pathlib import Path

from outlook_multichannel import (
    MailJob,
    MailService,
    MemoryMailStore,
    ServerChannelConfig,
    SqliteMailStore,
    UploadedFile,
    asset_path,
    extract_data_uri_images,
    html_to_text,
    job_input_from_mapping,
    normalize_subject,
    read_asset,
    render_addin_manifest,
    subject_matches,
)
from outlook_multichannel.assets import is_servable, render_asset_template
from outlook_multichannel.service import NotFoundError, ValidationError

PNG_1PX = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06"
    b"\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\xff\xff?\x00\x05"
    b"\xfe\x02\xfe\xdc\xccY\xe7\x00\x00\x00\x00IEND\xaeB`\x82"
)
PNG_DATA_URI = "data:image/png;base64," + __import__("base64").b64encode(PNG_1PX).decode()


class SubjectTests(unittest.TestCase):
    def test_normalize_subject_strips_prefixes(self):
        self.assertEqual(normalize_subject("RE: FWD:  Hello   World "), "hello world")
        self.assertEqual(normalize_subject("AW[2]: Re: Test"), "test")

    def test_subject_match_modes(self):
        self.assertTrue(subject_matches("Re: Test_2", "Test_2"))
        self.assertTrue(subject_matches("Test_2 extra", "Test_2", "startswith"))
        self.assertTrue(subject_matches("xx Test_2 yy", "Test_2", "contains"))
        self.assertTrue(subject_matches("RE: Test_2", "Test_2", "exact"))
        self.assertFalse(subject_matches("Test_2 extra", "Test_2", "exact"))
        self.assertFalse(subject_matches("", "Test_2"))

    def test_html_to_text(self):
        text = html_to_text("<p>Hello <b>world</b></p><table><tr><td>A</td><td>B</td></tr></table>")
        self.assertIn("Hello world", text)
        self.assertIn("A", text)
        self.assertIn("B", text)


class HtmlUtilsTests(unittest.TestCase):
    def test_extract_data_uri(self):
        html = f'<p>hi</p><img src="{PNG_DATA_URI}">'
        rewritten, images = extract_data_uri_images(html)
        self.assertEqual(len(images), 1)
        self.assertIn("cid:", rewritten)
        self.assertNotIn("data:image", rewritten)
        self.assertEqual(images[0]["content_type"], "image/png")
        self.assertTrue(images[0]["data"].startswith(b"\x89PNG"))

    def test_extract_respects_limit(self):
        html = f'<img src="{PNG_DATA_URI}"><img src="{PNG_DATA_URI}">'
        rewritten, images = extract_data_uri_images(html, max_images=1)
        self.assertEqual(len(images), 1)
        self.assertEqual(rewritten.count("data:image"), 1)
        self.assertEqual(rewritten.count("cid:"), 1)

    def test_invalid_data_uri_untouched(self):
        html = '<img src="data:image/png;base64,!!!notbase64!!!">'
        rewritten, images = extract_data_uri_images(html)
        self.assertEqual(images, [])
        self.assertEqual(rewritten, html)


class ServiceTests(unittest.TestCase):
    def setUp(self):
        self.store = MemoryMailStore()
        self.service = MailService(self.store)

    def test_create_job_html_data_uri(self):
        data = job_input_from_mapping(
            {
                "channel": "client",
                "action": "create",
                "subject": "Hello",
                "body": f'<p>Hi</p><img src="{PNG_DATA_URI}">',
                "body_is_html": "1",
            }
        )
        job = self.service.create_job(data)
        self.assertTrue(job.body_is_html)
        self.assertIn("cid:", job.body)
        payload = self.service.job_payload(job.id)
        self.assertEqual(payload["html"], True)
        self.assertEqual(len(payload["inline_images"]), 1)
        self.assertTrue(payload["inline_images"][0]["url"].endswith("/inline-images/1/"))

    def test_create_job_uploaded_inline_with_cid(self):
        data = job_input_from_mapping(
            {"channel": "addin", "body": '<img src="cid:my-cid">', "body_is_html": "1"},
            inline_images=[UploadedFile("pic.png", "image/png", PNG_1PX)],
            inline_image_cids=["my-cid"],
        )
        job = self.service.create_job(data)
        payload = self.service.job_payload(job.id)
        self.assertEqual(payload["inline_images"][0]["content_id"], "my-cid")
        self.assertEqual(payload["inline_images"][0]["content_type"], "image/png")

    def test_create_job_attachment_and_custom_url(self):
        data = job_input_from_mapping(
            {"channel": "server"},
            attachments=[UploadedFile("report.txt", "text/plain", b"hello")],
        )
        job = self.service.create_job(data)
        payload = self.service.job_payload(
            job.id, url_builder=lambda job_id, kind, file_id: f"https://x.test/{job_id}/{kind}/{file_id}"
        )
        self.assertEqual(payload["attachments"][0]["name"], "report.txt")
        self.assertEqual(payload["attachments"][0]["size"], 5)
        self.assertEqual(payload["attachments"][0]["url"], f"https://x.test/{job.id}/attachment/1")

    def test_invalid_channel_and_action(self):
        with self.assertRaises(ValidationError):
            self.service.create_job(job_input_from_mapping({"channel": "fax"}))
        with self.assertRaises(ValidationError):
            self.service.create_job(job_input_from_mapping({"channel": "client", "action": "archive"}))

    def test_record_result(self):
        job = self.service.create_job(job_input_from_mapping({"channel": "client"}))
        updated = self.service.record_result(job.id, True, {"x": 1})
        self.assertEqual(updated.status, "done")
        self.assertIn('"x": 1', updated.detail)
        updated = self.service.record_result(job.id, False, None, "boom")
        self.assertEqual(updated.status, "failed")
        self.assertEqual(updated.error, "boom")

    def test_missing_job(self):
        with self.assertRaises(NotFoundError):
            self.service.get_job(999)

    def test_jobs_summary_and_addin_jobs(self):
        self.service.create_job(job_input_from_mapping({"channel": "addin", "subject": "A"}))
        self.service.create_job(job_input_from_mapping({"channel": "client", "subject": "B"}))
        summary = self.service.jobs_summary()
        self.assertEqual(len(summary), 2)
        self.assertEqual(summary[0]["subject"], "B")
        addin = self.service.addin_jobs()
        self.assertEqual([j["subject"] for j in addin], ["A"])

    def test_server_dry_run_writes_eml(self):
        with tempfile.TemporaryDirectory() as tmp:
            config = ServerChannelConfig(transport="", outbox_dir=Path(tmp))
            service = MailService(self.store, server_config=config)
            data = job_input_from_mapping(
                {
                    "channel": "server",
                    "action": "send",
                    "to": "a@example.com; b@example.com",
                    "subject": "Dry run",
                    "body": f'<p>Hello</p><img src="{PNG_DATA_URI}">',
                    "body_is_html": "1",
                },
                attachments=[UploadedFile("file.txt", "text/plain", b"payload")],
            )
            job = service.create_job(data)
            detail = service.send_server_side(job.id)
            self.assertIn("Dry run", detail)
            eml = Path(tmp) / f"job_{job.id}.eml"
            self.assertTrue(eml.is_file())
            msg = email.message_from_bytes(eml.read_bytes(), policy=policy.default)
            self.assertEqual(msg["Subject"], "Dry run")
            self.assertEqual(msg["To"], "a@example.com, b@example.com")
            self.assertTrue(msg.is_multipart())
            types = {part.get_content_type() for part in msg.walk()}
            self.assertIn("multipart/alternative", types)
            self.assertIn("multipart/related", types)
            self.assertIn("text/html", types)
            self.assertIn("text/plain", types)
            self.assertIn("text/plain", types)
            attachments = [p for p in msg.iter_attachments()]
            names = {p.get_filename() for p in attachments}
            self.assertIn("file.txt", names)
            cid_parts = [p for p in msg.walk() if p.get("Content-ID")]
            self.assertEqual(len(cid_parts), 1)
            self.assertEqual(service.get_job(job.id).status, "done")

    def test_server_transport_error_is_recorded(self):
        with tempfile.TemporaryDirectory() as tmp:
            config = ServerChannelConfig(transport="smtp", outbox_dir=Path(tmp))
            # SMTP user missing -> MailerError, job marked failed.
            service = MailService(self.store, server_config=config)
            job = service.create_job(job_input_from_mapping({"channel": "server", "action": "send"}))
            from outlook_multichannel import MailerError

            with self.assertRaises(MailerError):
                service.send_server_side(job.id)
            self.assertEqual(service.get_job(job.id).status, "failed")
            self.assertIn("SMTP_USER", service.get_job(job.id).error)

    def test_get_attachment_roundtrip(self):
        job = self.service.create_job(
            job_input_from_mapping(
                {"channel": "client"},
                attachments=[UploadedFile("a.bin", "application/octet-stream", b"123")],
            )
        )
        stored = self.service.get_attachment(job.id, 1)
        self.assertEqual(stored.data, b"123")
        self.assertEqual(stored.filename, "a.bin")
        with self.assertRaises(NotFoundError):
            self.service.get_attachment(job.id, 99)


class StorageTests(unittest.TestCase):
    def test_sqlite_roundtrip(self):
        with tempfile.TemporaryDirectory() as tmp:
            store = SqliteMailStore(Path(tmp) / "db.sqlite3", Path(tmp) / "media")
            job = store.create_job(
                MailJob(channel="client", subject="SQL", body="<b>x</b>", body_is_html=True),
                [("a.txt", "text/plain", b"abc")],
                [("cid-1", "i.png", "image/png", PNG_1PX)],
            )
            self.assertTrue(job.body_is_html)
            self.assertEqual(job.subject, "SQL")
            self.assertEqual(len(store.list_attachments(job.id)), 1)
            self.assertEqual(len(store.list_inline_images(job.id)), 1)
            self.assertEqual(store.get_attachment(job.id, 1).data, b"abc")
            self.assertEqual(store.get_inline_image(job.id, 1).content_id, "cid-1")
            loaded = store.load_job(job.id)
            self.assertEqual(loaded.job.subject, "SQL")
            self.assertEqual(loaded.attachments[0].data, b"abc")
            self.assertEqual(loaded.inline_images[0].content_id, "cid-1")
            updated = store.update_job(job.id, status="done", detail="ok")
            self.assertEqual(updated.status, "done")
            self.assertEqual(store.get_job(job.id).detail, "ok")
            self.assertEqual([j.id for j in store.list_jobs()], [job.id])
            self.assertEqual(store.list_jobs(channel="addin"), [])
            store.save_token("u@example.com", "smtp", "enc")
            self.assertEqual(store.get_token("u@example.com", "smtp"), "enc")
            self.assertEqual([(t.email, t.flow) for t in store.list_tokens()], [("u@example.com", "smtp")])

    def test_memory_store_is_token_store(self):
        from outlook_multichannel.storage import TokenStore

        store = MemoryMailStore()
        self.assertIsInstance(store, TokenStore)


class AssetTests(unittest.TestCase):
    def test_servable_roots(self):
        self.assertTrue(is_servable("web/app.js"))
        self.assertTrue(is_servable("addin/taskpane.js"))
        self.assertFalse(is_servable("client/native_host/native_host.py"))
        self.assertFalse(is_servable("../pyproject.toml"))
        self.assertFalse(is_servable("web/does-not-exist.js"))

    def test_read_asset(self):
        data = read_asset("web/outlook-bridge.js")
        self.assertIn(b"window.OutlookBridge", data)
        self.assertTrue(asset_path("web/rich-editor.js").is_file())

    def test_render_ui_template(self):
        html = render_asset_template("web/ui.html", api_base="/api/outlook")
        self.assertIn('content="/api/outlook"', html)
        self.assertIn("/api/outlook/assets/web/outlook-bridge.js", html)
        self.assertNotIn("{{API_BASE}}", html)

    def test_render_addin_manifest(self):
        xml = render_addin_manifest("https://mail.example.com")
        self.assertIn("https://mail.example.com/api/outlook/addin/", xml)
        self.assertIn("https://mail.example.com/api/outlook/assets/addin/icons/icon16.png", xml)
        self.assertNotIn("{{", xml)
        # stable generated add-in id for the same origin
        self.assertEqual(xml, render_addin_manifest("https://mail.example.com"))

    def test_client_assets_present(self):
        from outlook_multichannel import client_asset_dir

        client = client_asset_dir()
        self.assertTrue((client / "extension" / "manifest.json").is_file())
        self.assertTrue((client / "native_host" / "native_host.py").is_file())
        self.assertTrue((client / "local_helper" / "helper.py").is_file())
        self.assertTrue((client / "packaging" / "install" / "Install-OutlookBridge.ps1").is_file())

    def test_cli_export_and_manifest(self):
        import contextlib
        import io

        from outlook_multichannel.cli import main

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "client"
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(main(["export-client-assets", "--out", str(out)]), 0)
            self.assertTrue((out / "extension" / "manifest.json").is_file())
            manifest = Path(tmp) / "manifest.xml"
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(
                    main(
                        [
                            "render-addin-manifest",
                            "--origin",
                            "https://mail.example.com",
                            "--out",
                            str(manifest),
                        ]
                    ),
                    0,
                )
            self.assertIn("https://mail.example.com", manifest.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
