# FormatFlow

FormatFlow is a Flask file-conversion app with a single-page drag-and-drop interface, batch conversion, and PDF tools.

## Requirements

- Python 3.10 or later
- LibreOffice for DOCX-to-PDF conversion

## Run locally

From the `formatflow` directory:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r backend\requirements.txt
python -m backend.main
```

Open [http://127.0.0.1:8000](http://127.0.0.1:8000) in a browser. The local server binds to `127.0.0.1` by default.

## LibreOffice

DOCX-to-PDF conversion uses LibreOffice in headless mode. Install LibreOffice on the machine running the server and make sure `soffice` is available on `PATH` (on Windows, this is commonly `soffice.exe`). Restart the server after changing `PATH`. Other conversion types do not require LibreOffice.

## Supported conversions

| Input | Output formats |
| --- | --- |
| PDF | DOCX, TXT, PNG, JPG |
| DOCX | PDF, TXT |
| BMP, GIF, JPEG, JPG, PNG, TIF, TIFF, WEBP | BMP, JPG, PNG, TIFF, WEBP, PDF |
| CSV | XLSX |
| XLSX | CSV |
| CSV, XLSX | JSON, XML |
| JSON, XML | CSV, XLSX, JSON, XML |

JSON is represented as an array of objects, with the first CSV/XLSX row as field names. XML uses the FormatFlow `<table><row><field name="...">...</field></row></table>` structure. XLSX conversions use the active worksheet. PDF text extraction does not perform OCR. Multi-page PDF-to-image conversions download a ZIP containing one image per page.

Image conversions can optionally resize the output by width, height, or both (up to 10,000 pixels per side). The aspect-ratio option is enabled by default: one dimension scales proportionally, while two dimensions fit the image within the requested bounds. Disable it to stretch to the exact dimensions. Resized images are limited to 40 million pixels.

## PDF tools and batch conversion

- **Merge PDFs:** select 2–20 PDFs; pages are combined in selection order.
- **Split PDF:** downloads a ZIP containing one PDF per page.
- **Compress PDF:** applies lossless PDF optimization; the resulting file size depends on the source content.
- **Batch convert:** choose an output format for each file, convert up to 5 files (up to 3 PDFs), and download the results in a ZIP.

Uploads are streamed into a private temporary directory and limited to 50 MB per file and 100 MB combined per request. Converted output is limited to 250 MB. The server validates file signatures and Office archive contents. Processing also limits PDFs to 500 pages, rendered pages and images to 40 million pixels (100 million total for PDF-to-image), JSON/XML inputs to 10 MB, tabular conversions to 100,000 data rows, and expanded Office archives to 250 MB.

## Jobs and operations

The UI submits work to `POST /api/jobs`, polls `GET /api/jobs/{job_id}`, and downloads completed output from `/api/jobs/{job_id}/download`. It displays job progress and supports retrying failed jobs. Queued jobs can be cancelled; running conversions cannot be interrupted. Inputs and outputs are retained for up to one hour. Expired job files are removed by a background cleanup task; abandoned directories older than 24 hours are swept at startup.

The in-process queue has two conversion workers and accepts at most eight active jobs by default. Job state is in memory: a server restart clears job status and active jobs. Health endpoints are available at `/health/live` and `/health/ready`. API responses include a generated request ID and security headers.

## Single-server deployment

Run one WSGI process because the job queue and job status are process-local. Waitress is included as a production-capable WSGI server; put it behind a TLS-terminating reverse proxy, set the proxy request-body limit slightly above 100 MB for multipart overhead, and require authentication before exposing the service beyond a trusted network. FormatFlow does not provide user authentication or cross-instance coordination.

Example PowerShell launch from the `formatflow` directory:

```powershell
$env:FORMATFLOW_TEMP_DIR = "D:\FormatFlow\private-temp"
waitress-serve --host=127.0.0.1 --port=8000 backend.main:app
```

Keep the temp directory private and on a volume with enough free space. Tune the queue with `FORMATFLOW_MAX_WORKERS` (1–16), `FORMATFLOW_MAX_ACTIVE_JOBS` (at least the worker count, up to 128), and `FORMATFLOW_JOB_RETENTION_SECONDS` (300–86,400). `FORMATFLOW_TEMP_DIR` sets the temporary storage location.

## Google Search indexing

After deploying to a public HTTPS URL, configure these environment variables on the host:

- `FORMATFLOW_PUBLIC_URL`: the canonical public URL, for example `https://formatflow.example` (a trailing slash is optional).
- `GOOGLE_SITE_VERIFICATION`: the verification token from Google Search Console's HTML tag method.

FormatFlow serves `/robots.txt` and `/sitemap.xml`. The sitemap includes the public homepage; the robots file allows page crawling, excludes API/health routes, and points crawlers to the sitemap. The homepage includes a canonical URL and Google verification tag when configured. Without `FORMATFLOW_PUBLIC_URL`, the sitemap responds with `503` rather than publishing an incorrect host.

In [Google Search Console](https://search.google.com/search-console), add the site as a **URL-prefix property**. For HTML-tag verification, copy the token value into `GOOGLE_SITE_VERIFICATION` and redeploy. The provided HTML-file verification is also served at `/googleb0606aacb1a6286c.html`; deploy the app and verify that property in Search Console. Once verified, submit `https://YOUR-DOMAIN/sitemap.xml` under **Sitemaps**. Indexing is controlled by Google and can take time; submitting the sitemap does not guarantee inclusion or ranking.

Do not expose the app directly to the public internet: authentication and distributed queue coordination are intentionally left to the reverse proxy/deployment environment. Multiple processes or instances do not share job state.

Wasmer's WASIX Python build cannot currently deploy FormatFlow: its `wasix_wasm32` package target has no compatible PyMuPDF wheel, which is required by the PDF features. Use a deployment host that runs standard Linux Docker containers and build with the Dockerfile in this directory. For a standard Linux source deployment instead, set the project root to `formatflow`, install with `python -m pip install -r requirements.txt`, and start with `waitress-serve --listen=0.0.0.0:$PORT backend.main:app`; this still requires LibreOffice for DOCX-to-PDF conversion.

## Docker deployment

From the `formatflow` directory, build and run the container:

```powershell
docker build -t formatflow:latest .
docker run -d --name formatflow --restart unless-stopped `
  -p 127.0.0.1:8001:8000 `
  -v formatflow-data:/var/lib/formatflow `
  formatflow:latest
```

Open [http://127.0.0.1:8001](http://127.0.0.1:8001). This example uses host port 8001 so it can run alongside the local server; change it to `8000:8000` if port 8000 is free. The image includes LibreOffice Writer and fonts for DOCX-to-PDF conversion, runs as a non-root user, and has a `/health/ready` Docker health check. The named volume stores temporary work files; FormatFlow deletes completed job files after their retention period.

Use `docker logs -f formatflow` to view logs and `docker stop formatflow` to stop the container. For production, put it behind an HTTPS reverse proxy with authentication. Keep a single container instance because queued-job state is held in memory.

## Tests

Run the job-queue unit tests from `formatflow`:

```powershell
python -m unittest discover -s tests
```
