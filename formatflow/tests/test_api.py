import io
import json
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import pymupdf
from PIL import Image
from backend import main
from backend.jobs import JobManager


class FormatFlowApiTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.upload_root = Path(self.temporary_directory.name) / "uploads"
        self.upload_root.mkdir()
        self.manager = JobManager(max_workers=1, max_active_jobs=4, retention_seconds=60)
        self.upload_root_patch = patch.object(main, "UPLOAD_ROOT", self.upload_root)
        self.manager_patch = patch.object(main, "JOB_MANAGER", self.manager)
        self.upload_root_patch.start()
        self.manager_patch.start()
        main.app.config.update(TESTING=True)
        self.client = main.app.test_client()

    def tearDown(self):
        self.manager.close()
        self.manager_patch.stop()
        self.upload_root_patch.stop()
        self.temporary_directory.cleanup()

    def test_home_and_health_endpoints(self):
        page = self.client.get("/")
        try:
            self.assertEqual(page.status_code, 200)
            self.assertIn(b"One workspace.", page.data)
            self.assertIn(b'name="robots" content="index, follow"', page.data)
        finally:
            page.close()

        live = self.client.get("/health/live")
        self.assertEqual(live.json, {"status": "ok"})
        self.assertTrue(live.headers["X-Request-ID"])
        self.assertEqual(live.headers["X-Content-Type-Options"], "nosniff")

        ready = self.client.get("/health/ready")
        self.assertEqual(ready.status_code, 200)
        self.assertEqual(ready.json["status"], "ready")

    def test_search_engine_routes_use_configured_public_url(self):
        with (
            patch.object(main, "PUBLIC_SITE_URL", "https://formatflow.example"),
            patch.object(main, "GOOGLE_SITE_VERIFICATION", "verification-token"),
        ):
            page = self.client.get("/")
            self.assertIn(
                b'<link rel="canonical" href="https://formatflow.example/">',
                page.data,
            )
            self.assertIn(
                b'<meta name="google-site-verification" content="verification-token">',
                page.data,
            )

            robots = self.client.get("/robots.txt")
            self.assertEqual(robots.status_code, 200)
            self.assertIn(b"Disallow: /api/", robots.data)
            self.assertIn(
                b"Sitemap: https://formatflow.example/sitemap.xml",
                robots.data,
            )

            sitemap = self.client.get("/sitemap.xml")
            self.assertEqual(sitemap.status_code, 200)
            self.assertEqual(sitemap.mimetype, "application/xml")
            self.assertIn(b"<loc>https://formatflow.example/</loc>", sitemap.data)

    def test_google_site_verification_file(self):
        response = self.client.get("/googleb0606aacb1a6286c.html")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.get_data(as_text=True),
            "google-site-verification: googleb0606aacb1a6286c.html",
        )

    def test_favicon_is_served_as_svg(self):
        response = self.client.get("/favicon.svg")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "image/svg+xml")
        self.assertIn(b"<svg", response.data)

    def test_sitemap_requires_a_configured_public_site_url(self):
        with patch.object(main, "PUBLIC_SITE_URL", ""):
            response = self.client.get("/sitemap.xml")
        self.assertEqual(response.status_code, 503)
        self.assertIn(b"FORMATFLOW_PUBLIC_URL", response.data)

    def test_formats_and_unsupported_file_errors(self):
        formats = self.client.get("/api/formats?filename=records.csv")
        self.assertEqual(formats.status_code, 200)
        self.assertEqual(formats.json["target_formats"], ["xlsx", "json", "xml"])

        unsupported = self.client.get("/api/formats?filename=archive.exe")
        self.assertEqual(unsupported.status_code, 415)
        self.assertIn("detail", unsupported.json)

    def test_job_conversion_and_download(self):
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "convert",
                "target_format": "json",
                "file": (io.BytesIO(b"name,age\nAda,36\n"), "records.csv"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 202, response.json)
        job_id = response.json["job_id"]

        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            job = self.client.get(f"/api/jobs/{job_id}").json
            if job["status"] in {"succeeded", "failed"}:
                break
            time.sleep(0.01)
        self.assertEqual(job["status"], "succeeded", job)

        download = self.client.get(f"/api/jobs/{job_id}/download")
        try:
            self.assertEqual(download.status_code, 200)
            self.assertEqual(json.loads(download.data)[0]["name"], "Ada")
            self.assertIn("records.json", download.headers["Content-Disposition"])
        finally:
            download.close()

    def test_image_job_resizes_with_requested_dimensions(self):
        source = io.BytesIO()
        Image.new("RGB", (120, 60), "#008080").save(source, format="PNG")
        source.seek(0)
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "convert",
                "target_format": "png",
                "image_width": "200",
                "image_height": "200",
                "keep_aspect_ratio": "true",
                "file": (source, "photo.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 202, response.json)
        job_id = response.json["job_id"]

        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            job = self.client.get(f"/api/jobs/{job_id}").json
            if job["status"] in {"succeeded", "failed"}:
                break
            time.sleep(0.01)
        self.assertEqual(job["status"], "succeeded", job)

        download = self.client.get(f"/api/jobs/{job_id}/download")
        try:
            with Image.open(io.BytesIO(download.data)) as image:
                self.assertEqual(image.size, (200, 100))
        finally:
            download.close()

    def test_image_job_rejects_out_of_range_dimensions(self):
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "convert",
                "target_format": "png",
                "image_width": "10001",
                "file": (io.BytesIO(b"image data"), "photo.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 422)
        self.assertIn("detail", response.json)

    def test_image_job_rejects_exact_dimensions_over_pixel_limit(self):
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "convert",
                "target_format": "png",
                "image_width": "10000",
                "image_height": "5000",
                "keep_aspect_ratio": "false",
                "file": (io.BytesIO(b"image data"), "photo.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 422)
        self.assertIn("detail", response.json)

    def test_legacy_and_batch_conversion_routes(self):
        response = self.client.post(
            "/api/convert",
            data={
                "target_format": "json",
                "file": (io.BytesIO(b"name\nAda\n"), "records.csv"),
            },
            content_type="multipart/form-data",
        )
        try:
            self.assertEqual(response.status_code, 200)
            self.assertEqual(json.loads(response.data)[0]["name"], "Ada")
        finally:
            response.close()

        batch = self.client.post(
            "/api/batch/convert",
            data={
                "target_format": "json",
                "files": [
                    (io.BytesIO(b"name\nAda\n"), "one.csv"),
                    (io.BytesIO(b"name\nGrace\n"), "two.csv"),
                ],
            },
            content_type="multipart/form-data",
        )
        try:
            self.assertEqual(batch.status_code, 200)
            with ZipFile(io.BytesIO(batch.data)) as archive:
                self.assertEqual(len(archive.namelist()), 2)
        finally:
            batch.close()

    def test_batch_job_supports_an_output_format_for_each_file(self):
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "batch_convert",
                "files": [
                    (io.BytesIO(b"name\nAda\n"), "person.csv"),
                    (io.BytesIO(b"city\nLondon\n"), "place.csv"),
                ],
                "target_formats": ["json", "xml"],
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 202, response.json)
        job_id = response.json["job_id"]

        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            job = self.client.get(f"/api/jobs/{job_id}").json
            if job["status"] in {"succeeded", "failed"}:
                break
            time.sleep(0.01)
        self.assertEqual(job["status"], "succeeded", job)

        download = self.client.get(f"/api/jobs/{job_id}/download")
        try:
            with ZipFile(io.BytesIO(download.data)) as archive:
                self.assertEqual(
                    archive.namelist(),
                    ["01-person.json", "02-place.xml"],
                )
                self.assertEqual(json.loads(archive.read("01-person.json"))[0]["name"], "Ada")
                self.assertIn(b"<field name=\"city\">London</field>", archive.read("02-place.xml"))
        finally:
            download.close()

    def test_pdf_tool_routes(self):
        source = pymupdf.open()
        source.new_page().insert_text((72, 72), "FormatFlow")
        pdf_bytes = source.tobytes()
        source.close()

        compressed = self.client.post(
            "/api/pdf/compress",
            data={"file": (io.BytesIO(pdf_bytes), "source.pdf")},
            content_type="multipart/form-data",
        )
        try:
            self.assertEqual(compressed.status_code, 200)
            self.assertTrue(compressed.data.startswith(b"%PDF-"))
        finally:
            compressed.close()

        split = self.client.post(
            "/api/pdf/split",
            data={"file": (io.BytesIO(pdf_bytes), "source.pdf")},
            content_type="multipart/form-data",
        )
        try:
            self.assertEqual(split.status_code, 200)
            with ZipFile(io.BytesIO(split.data)) as archive:
                self.assertEqual(archive.namelist(), ["page-001.pdf"])
        finally:
            split.close()

        merged = self.client.post(
            "/api/pdf/merge",
            data={
                "files": [
                    (io.BytesIO(pdf_bytes), "first.pdf"),
                    (io.BytesIO(pdf_bytes), "second.pdf"),
                ],
            },
            content_type="multipart/form-data",
        )
        try:
            self.assertEqual(merged.status_code, 200)
            self.assertTrue(merged.data.startswith(b"%PDF-"))
        finally:
            merged.close()

    def test_invalid_upload_returns_json_validation_error(self):
        response = self.client.post(
            "/api/jobs",
            data={
                "operation": "pdf_compress",
                "file": (io.BytesIO(b"not a pdf"), "invalid.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 422)
        self.assertIn("detail", response.json)


if __name__ == "__main__":
    unittest.main()
