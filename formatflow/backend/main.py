import atexit
import logging
import os
import shutil
import tempfile
import threading
import time
import uuid
import zipfile
from html import escape as escape_html
from pathlib import Path
from urllib.parse import urlsplit
from xml.etree.ElementTree import ParseError
from xml.sax.saxutils import escape as escape_xml

from docx.opc.exceptions import PackageNotFoundError
from flask import Flask, Response, g, jsonify, make_response, request, send_file
from openpyxl.utils.exceptions import InvalidFileException
from PIL import Image, UnidentifiedImageError
import pymupdf
from werkzeug.datastructures import FileStorage
from werkzeug.exceptions import HTTPException

from .converters import (
    ConversionError,
    IMAGE_FORMATS,
    LibreOfficeUnavailableError,
    MAX_IMAGE_DIMENSION,
    MAX_IMAGE_PIXELS,
    compress_pdf,
    convert_file,
    merge_pdfs,
    output_mime_type,
    split_pdf,
    targets_for,
    validate_input_file,
)
from .jobs import (
    JobConflictError,
    JobManager,
    JobNotFoundError,
    JobQueueFullError,
)


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s %(message)s",
)
LOGGER = logging.getLogger("formatflow")


class ApiError(Exception):
    def __init__(self, status_code: int, detail: str) -> None:
        super().__init__(detail)
        self.status_code = status_code
        self.detail = detail


def _environment_integer(name: str, default: int, minimum: int, maximum: int) -> int:
    value = os.environ.get(name)
    if value is None:
        return default
    try:
        parsed = int(value)
    except ValueError as error:
        raise RuntimeError(f"{name} must be an integer.") from error
    if not minimum <= parsed <= maximum:
        raise RuntimeError(f"{name} must be between {minimum} and {maximum}.")
    return parsed


ROOT_DIR = Path(__file__).resolve().parent.parent
FRONTEND_FILE = ROOT_DIR / "frontend" / "index.html"
FAVICON_FILE = ROOT_DIR / "frontend" / "favicon.svg"
GOOGLE_VERIFICATION_FILE = ROOT_DIR / "googleb0606aacb1a6286c.html"
UPLOAD_ROOT = Path(
    os.environ.get("FORMATFLOW_TEMP_DIR")
    or str(Path(tempfile.gettempdir()) / "formatflow")
).expanduser().resolve()
MAX_UPLOAD_BYTES = 50 * 1024 * 1024
MAX_TOTAL_UPLOAD_BYTES = 100 * 1024 * 1024
MAX_OUTPUT_BYTES = 250 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 1024 * 1024
MAX_BATCH_FILES = 5
MAX_PDF_BATCH_FILES = 3
MAX_MERGE_FILES = 20
MAX_WORKERS = _environment_integer("FORMATFLOW_MAX_WORKERS", 2, 1, 16)
MAX_ACTIVE_JOBS = _environment_integer(
    "FORMATFLOW_MAX_ACTIVE_JOBS",
    max(8, MAX_WORKERS),
    MAX_WORKERS,
    128,
)
JOB_RETENTION_SECONDS = _environment_integer("FORMATFLOW_JOB_RETENTION_SECONDS", 60 * 60, 300, 86400)
PUBLIC_SITE_URL = os.environ.get("FORMATFLOW_PUBLIC_URL", "").strip().rstrip("/")
GOOGLE_SITE_VERIFICATION = os.environ.get("GOOGLE_SITE_VERIFICATION", "").strip()
if PUBLIC_SITE_URL:
    parsed_public_site_url = urlsplit(PUBLIC_SITE_URL)
    if (
        parsed_public_site_url.scheme not in {"http", "https"}
        or not parsed_public_site_url.netloc
        or parsed_public_site_url.query
        or parsed_public_site_url.fragment
    ):
        raise RuntimeError("FORMATFLOW_PUBLIC_URL must be an absolute HTTP(S) URL without a query or fragment.")
CONVERSION_SLOTS = threading.BoundedSemaphore(MAX_WORKERS)
JOB_MANAGER = JobManager(
    max_workers=MAX_WORKERS,
    max_active_jobs=MAX_ACTIVE_JOBS,
    retention_seconds=JOB_RETENTION_SECONDS,
)
INVALID_FILE_ERRORS = (
    OSError,
    ValueError,
    RuntimeError,
    TypeError,
    IndexError,
    KeyError,
    zipfile.BadZipFile,
    PackageNotFoundError,
    InvalidFileException,
    UnidentifiedImageError,
    Image.DecompressionBombError,
    pymupdf.FileDataError,
    ParseError,
)


def _remove_stale_upload_dirs() -> None:
    cutoff = time.time() - 24 * 60 * 60
    for path in UPLOAD_ROOT.glob("formatflow-*"):
        try:
            if path.is_dir() and path.stat().st_mtime < cutoff:
                shutil.rmtree(path, ignore_errors=True)
        except OSError:
            LOGGER.warning("Could not inspect a stale temporary directory")


UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)
_remove_stale_upload_dirs()

app = Flask("formatflow", static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = MAX_TOTAL_UPLOAD_BYTES + 1024 * 1024


@app.before_request
def start_request_log() -> None:
    g.request_id = uuid.uuid4().hex
    g.request_started_at = time.perf_counter()


@app.after_request
def add_security_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; script-src 'self' 'unsafe-inline'; "
        "style-src 'self' 'unsafe-inline'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'"
    )
    response.headers["X-Request-ID"] = getattr(g, "request_id", uuid.uuid4().hex)
    if request.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
    LOGGER.info(
        "request_id=%s method=%s path=%s status=%s duration_ms=%.2f",
        getattr(g, "request_id", "unknown"),
        request.method,
        request.path,
        response.status_code,
        (time.perf_counter() - getattr(g, "request_started_at", time.perf_counter())) * 1000,
    )
    return response


@app.errorhandler(ApiError)
def handle_api_error(error: ApiError):
    return jsonify(detail=error.detail), error.status_code


@app.errorhandler(LibreOfficeUnavailableError)
def handle_libreoffice_error(error: LibreOfficeUnavailableError):
    return jsonify(detail=str(error)), 503


@app.errorhandler(ConversionError)
def handle_conversion_error(error: ConversionError):
    return jsonify(detail=str(error)), 422


@app.errorhandler(HTTPException)
def handle_http_error(error: HTTPException):
    return jsonify(detail=error.description), error.code or 500


@app.errorhandler(Exception)
def handle_unexpected_error(error: Exception):
    LOGGER.exception(
        "request_id=%s path=%s failed",
        getattr(g, "request_id", "unknown"),
        request.path,
    )
    return jsonify(detail="An unexpected server error occurred."), 500


@app.get("/")
def home():
    page = FRONTEND_FILE.read_text(encoding="utf-8")
    seo_tags = ""
    if PUBLIC_SITE_URL:
        canonical_url = escape_html(f"{PUBLIC_SITE_URL}/", quote=True)
        seo_tags = (
            f'<link rel="canonical" href="{canonical_url}">\n'
            f'<meta property="og:url" content="{canonical_url}">'
        )
    if GOOGLE_SITE_VERIFICATION:
        verification = escape_html(GOOGLE_SITE_VERIFICATION, quote=True)
        seo_tags += f'\n<meta name="google-site-verification" content="{verification}">'
    response = make_response(page.replace("<!--FORMATFLOW_SEO-->", seo_tags))
    response.mimetype = "text/html"
    response.headers["Cache-Control"] = "no-store"
    return response


@app.get("/googleb0606aacb1a6286c.html")
def google_site_verification_file():
    verification_text = GOOGLE_VERIFICATION_FILE.read_text(encoding="utf-8").rstrip("\r\n")
    return Response(verification_text, mimetype="text/html")


@app.get("/favicon.svg")
def favicon():
    return Response(FAVICON_FILE.read_text(encoding="utf-8"), mimetype="image/svg+xml")


@app.get("/robots.txt")
def robots_txt():
    lines = [
        "User-agent: *",
        "Allow: /",
        "Disallow: /api/",
        "Disallow: /health/",
    ]
    if PUBLIC_SITE_URL:
        lines.append(f"Sitemap: {PUBLIC_SITE_URL}/sitemap.xml")
    return Response("\n".join(lines) + "\n", mimetype="text/plain")


@app.get("/sitemap.xml")
def sitemap_xml():
    if not PUBLIC_SITE_URL:
        return Response(
            "Set FORMATFLOW_PUBLIC_URL to your public HTTPS site URL to enable the sitemap.\n",
            status=503,
            mimetype="text/plain",
        )
    homepage_url = escape_xml(f"{PUBLIC_SITE_URL}/")
    sitemap = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
        f"<url><loc>{homepage_url}</loc></url>"
        "</urlset>"
    )
    return Response(sitemap, mimetype="application/xml")


@app.get("/health/live")
def liveness():
    return jsonify(status="ok")


@app.get("/health/ready")
def readiness():
    ready = UPLOAD_ROOT.is_dir() and os.access(UPLOAD_ROOT, os.W_OK)
    return jsonify(
        status="ready" if ready else "not_ready",
        jobs=JOB_MANAGER.stats(),
    ), 200 if ready else 503


@app.get("/api/formats")
def get_formats():
    filename = request.args.get("filename")
    if not filename:
        raise ApiError(422, "A filename is required.")
    formats = targets_for(filename)
    if not formats:
        raise ApiError(415, "This file type is not supported.")
    return jsonify(
        source_format=Path(filename).suffix.lower().lstrip("."),
        target_formats=formats,
    )


@app.post("/api/convert")
def convert():
    upload = request.files.get("file")
    target_format = request.form.get("target_format")
    if upload is None or not target_format:
        if upload is not None:
            upload.close()
        raise ApiError(422, "A file and target format are required.")
    filename = _safe_filename(upload.filename)
    uploads = [upload]
    work_dir: Path | None = None
    try:
        _validate_target(filename, target_format)
        image_width, image_height, keep_aspect_ratio = _parse_image_options(
            filename,
            request.form.get("image_width"),
            request.form.get("image_height"),
            request.form.get("keep_aspect_ratio", "true"),
        )
        work_dir = _new_work_dir_for_uploads(uploads)
        saved = _save_uploads(uploads, work_dir)
        output_dir = work_dir / "output"
        output_dir.mkdir()
        output = _run_conversion(
            convert_file,
            saved[0][1],
            target_format.lower().lstrip("."),
            output_dir,
            image_width,
            image_height,
            keep_aspect_ratio,
        )
        return _file_response(output, _output_name(filename, output), cleanup_dir=work_dir)
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        _close_uploads(uploads)


@app.post("/api/pdf/merge")
def merge_pdf_files():
    files = request.files.getlist("files")
    if not 2 <= len(files) <= MAX_MERGE_FILES:
        _close_uploads(files)
        raise ApiError(422, f"Select between 2 and {MAX_MERGE_FILES} PDF files to merge.")
    work_dir: Path | None = None
    try:
        work_dir = _new_work_dir_for_uploads(files)
        saved = _save_uploads(files, work_dir, expected_extension="pdf")
        output = _run_conversion(
            merge_pdfs,
            [path for _, path in saved],
            work_dir / "merged.pdf",
        )
        return _file_response(output, "merged.pdf", cleanup_dir=work_dir)
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        _close_uploads(files)


@app.post("/api/pdf/split")
def split_pdf_file():
    upload = request.files.get("file")
    if upload is None:
        raise ApiError(422, "A PDF file is required.")
    uploads = [upload]
    work_dir: Path | None = None
    try:
        work_dir = _new_work_dir_for_uploads(uploads)
        saved = _save_uploads(uploads, work_dir, expected_extension="pdf")
        output = _run_conversion(split_pdf, saved[0][1], work_dir)
        return _file_response(output, "split-pages.zip", cleanup_dir=work_dir)
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        _close_uploads(uploads)


@app.post("/api/pdf/compress")
def compress_pdf_file():
    upload = request.files.get("file")
    if upload is None:
        raise ApiError(422, "A PDF file is required.")
    uploads = [upload]
    work_dir: Path | None = None
    try:
        work_dir = _new_work_dir_for_uploads(uploads)
        saved = _save_uploads(uploads, work_dir, expected_extension="pdf")
        output = _run_conversion(compress_pdf, saved[0][1], work_dir / "compressed.pdf")
        return _file_response(output, "compressed.pdf", cleanup_dir=work_dir)
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        _close_uploads(uploads)


@app.post("/api/batch/convert")
def batch_convert():
    files = request.files.getlist("files")
    target_format = request.form.get("target_format")
    if not target_format:
        _close_uploads(files)
        raise ApiError(422, "A target format is required.")
    _validate_batch(files, target_format)
    work_dir: Path | None = None
    try:
        work_dir = _new_work_dir_for_uploads(files)
        saved = _save_uploads(files, work_dir)
        output = _make_batch_archive(
            saved,
            target_format.lower().lstrip("."),
            work_dir,
            None,
        )
        return _file_response(output, "converted-files.zip", cleanup_dir=work_dir)
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        _close_uploads(files)


@app.post("/api/jobs")
def create_job():
    operation = request.form.get("operation")
    target_format = request.form.get("target_format")
    target_formats = request.form.getlist("target_formats")
    upload = request.files.get("file")
    files = request.files.getlist("files")
    uploads = files + ([upload] if upload is not None else [])
    if not operation:
        _close_uploads(uploads)
        raise ApiError(422, "An operation is required.")

    try:
        reservation_id = JOB_MANAGER.reserve()
    except JobQueueFullError as error:
        _close_uploads(uploads)
        response = jsonify(detail=str(error))
        response.status_code = 429
        response.headers["Retry-After"] = "10"
        return response

    work_dir: Path | None = None
    try:
        image_width = image_height = None
        keep_aspect_ratio = True
        if operation == "convert":
            image_width, image_height, keep_aspect_ratio = _parse_image_options(
                _safe_filename(upload.filename) if upload is not None else "",
                request.form.get("image_width"),
                request.form.get("image_height"),
                request.form.get("keep_aspect_ratio", "true"),
            )
        elif request.form.get("image_width") or request.form.get("image_height"):
            raise ApiError(422, "Custom dimensions are only supported for single-image conversion.")
        selected_files, expected_extension = _validate_job_request(
            operation, upload, files, target_format, target_formats
        )
        work_dir = _new_work_dir("formatflow-job-")
        saved = _save_uploads(
            selected_files,
            work_dir,
            expected_extension=expected_extension,
        )
        task_target = target_formats if operation == "batch_convert" and target_formats else target_format
        task = _create_job_task(
            operation,
            saved,
            task_target,
            work_dir,
            image_width,
            image_height,
            keep_aspect_ratio,
        )
        job = JOB_MANAGER.submit(work_dir, task, reservation_id)
        return jsonify(job), 202
    except JobQueueFullError as error:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        response = jsonify(detail=str(error))
        response.status_code = 429
        response.headers["Retry-After"] = "10"
        return response
    except Exception:
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)
        raise
    finally:
        JOB_MANAGER.release(reservation_id)
        _close_uploads(uploads)


@app.get("/api/jobs/<job_id>")
def get_job(job_id: str):
    try:
        return jsonify(JOB_MANAGER.get(job_id))
    except JobNotFoundError as error:
        raise ApiError(404, str(error)) from error


@app.get("/api/jobs/<job_id>/download")
def download_job(job_id: str):
    try:
        output, filename = JOB_MANAGER.get_output(job_id)
    except JobNotFoundError as error:
        raise ApiError(404, str(error)) from error
    except JobConflictError as error:
        raise ApiError(409, str(error)) from error
    return _file_response(output, filename)


@app.post("/api/jobs/<job_id>/cancel")
def cancel_job(job_id: str):
    try:
        return jsonify(JOB_MANAGER.cancel(job_id))
    except JobNotFoundError as error:
        raise ApiError(404, str(error)) from error
    except JobConflictError as error:
        raise ApiError(409, str(error)) from error


@app.post("/api/jobs/<job_id>/retry")
def retry_job(job_id: str):
    try:
        return jsonify(JOB_MANAGER.retry(job_id)), 202
    except JobNotFoundError as error:
        raise ApiError(404, str(error)) from error
    except JobConflictError as error:
        raise ApiError(409, str(error)) from error
    except JobQueueFullError as error:
        response = jsonify(detail=str(error))
        response.status_code = 429
        response.headers["Retry-After"] = "10"
        return response


def _validate_job_request(
    operation: str,
    upload: FileStorage | None,
    files: list[FileStorage],
    target_format: str | None,
    target_formats: list[str] | None = None,
) -> tuple[list[FileStorage], str | None]:
    if operation == "convert":
        if upload is None or files:
            raise ApiError(422, "Single-file conversion requires one file.")
        _validate_target(_safe_filename(upload.filename), target_format or "")
        return [upload], None
    if operation == "batch_convert":
        if upload is not None or not files:
            raise ApiError(422, "Batch conversion requires one or more files.")
        formats = target_formats or [target_format or ""] * len(files)
        _validate_batch_targets(files, formats)
        return files, None
    if operation == "pdf_merge":
        if upload is not None or not 2 <= len(files) <= MAX_MERGE_FILES:
            raise ApiError(422, f"PDF merge requires between 2 and {MAX_MERGE_FILES} files.")
        return files, "pdf"
    if operation in {"pdf_split", "pdf_compress"}:
        if upload is None or files:
            raise ApiError(422, f"{operation} requires one PDF file.")
        return [upload], "pdf"
    raise ApiError(422, "Unknown conversion operation.")


def _parse_image_options(
    filename: str,
    raw_width: str | None,
    raw_height: str | None,
    raw_keep_aspect_ratio: str,
) -> tuple[int | None, int | None, bool]:
    def parse_dimension(value: str | None, label: str) -> int | None:
        if value is None or value.strip() == "":
            return None
        try:
            dimension = int(value)
        except ValueError as error:
            raise ApiError(422, f"Image {label.lower()} must be a whole number.") from error
        if not 1 <= dimension <= MAX_IMAGE_DIMENSION:
            raise ApiError(
                422,
                f"Image {label.lower()} must be between 1 and {MAX_IMAGE_DIMENSION:,} pixels.",
            )
        return dimension

    width = parse_dimension(raw_width, "width")
    height = parse_dimension(raw_height, "height")
    if width is None and height is None:
        return None, None, True
    if Path(filename).suffix.lower().lstrip(".") not in IMAGE_FORMATS:
        raise ApiError(422, "Custom dimensions are only supported for image files.")
    if raw_keep_aspect_ratio.lower() not in {"true", "false"}:
        raise ApiError(422, "Keep aspect ratio must be true or false.")
    keep_aspect_ratio = raw_keep_aspect_ratio.lower() == "true"
    if not keep_aspect_ratio and width is not None and height is not None:
        if width * height > MAX_IMAGE_PIXELS:
            raise ApiError(
                422,
                f"Resized images are limited to {MAX_IMAGE_PIXELS:,} pixels total.",
            )
    return width, height, keep_aspect_ratio


def _create_job_task(
    operation: str,
    saved: list[tuple[str, Path]],
    target_format: str | list[str] | None,
    work_dir: Path,
    image_width: int | None = None,
    image_height: int | None = None,
    keep_aspect_ratio: bool = True,
):
    def task(progress):
        _clear_job_outputs(work_dir)
        try:
            progress(10)
            if operation == "convert":
                output_dir = work_dir / "output"
                output_dir.mkdir()
                output = _bounded_conversion(
                    convert_file,
                    saved[0][1],
                    (target_format or "").lower().lstrip("."),
                    output_dir,
                    image_width,
                    image_height,
                    keep_aspect_ratio,
                )
                progress(95)
                return output, _output_name(saved[0][0], output)
            if operation == "batch_convert":
                formats = (
                    target_format
                    if isinstance(target_format, list)
                    else [(target_format or "").lower().lstrip(".")] * len(saved)
                )
                output = _make_batch_archive(
                    saved,
                    formats,
                    work_dir,
                    progress,
                )
                return output, "converted-files.zip"
            if operation == "pdf_merge":
                output = _bounded_conversion(
                    merge_pdfs,
                    [path for _, path in saved],
                    work_dir / "merged.pdf",
                )
                progress(95)
                return output, "merged.pdf"
            if operation == "pdf_split":
                output = _bounded_conversion(split_pdf, saved[0][1], work_dir)
                progress(95)
                return output, "split-pages.zip"
            if operation == "pdf_compress":
                output = _bounded_conversion(
                    compress_pdf,
                    saved[0][1],
                    work_dir / "compressed.pdf",
                )
                progress(95)
                return output, "compressed.pdf"
            raise ConversionError("Unknown conversion operation.")
        except Exception:
            _clear_job_outputs(work_dir)
            raise

    return task


def _make_batch_archive(
    saved: list[tuple[str, Path]],
    target_formats: str | list[str],
    work_dir: Path,
    progress,
) -> Path:
    formats = (
        [target_formats] * len(saved)
        if isinstance(target_formats, str)
        else [target_format.lower().lstrip(".") for target_format in target_formats]
    )
    if len(formats) != len(saved):
        raise ConversionError("Choose one output format for each batch file.")
    archive_path = work_dir / "converted-files.zip"
    with zipfile.ZipFile(archive_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for index, (filename, source) in enumerate(saved, start=1):
            if progress is not None:
                progress(10 + int(80 * (index - 1) / len(saved)))
            result_dir = work_dir / f"result-{index:03d}"
            result_dir.mkdir(exist_ok=True)
            output = _bounded_conversion(convert_file, source, formats[index - 1], result_dir)
            archive_stem = f"{index:02d}-{_safe_stem(filename)}"
            if output.suffix.lower() == ".zip":
                with zipfile.ZipFile(output) as converted_archive:
                    for member in converted_archive.namelist():
                        archive.writestr(
                            f"{archive_stem}-{Path(member).name}",
                            converted_archive.read(member),
                        )
            else:
                archive.write(output, f"{archive_stem}.{output.suffix.lstrip('.')}")
            if progress is not None:
                progress(10 + int(80 * index / len(saved)))
    _validate_output_size(archive_path)
    return archive_path


def _validate_batch(files: list[FileStorage], target_format: str) -> None:
    _validate_batch_targets(files, [target_format] * len(files))


def _validate_batch_targets(files: list[FileStorage], target_formats: list[str]) -> None:
    if not files:
        raise ApiError(422, "Select at least one file.")
    if len(target_formats) != len(files):
        raise ApiError(422, "Choose an output format for each batch file.")
    extensions = [Path(_safe_filename(file.filename)).suffix.lower().lstrip(".") for file in files]
    max_files = MAX_PDF_BATCH_FILES if all(extension == "pdf" for extension in extensions) else MAX_BATCH_FILES
    if len(files) > max_files:
        raise ApiError(422, f"Batch conversion supports up to {max_files} files.")
    for extension, target_format in zip(extensions, target_formats):
        target_format = target_format.lower().lstrip(".")
        if target_format not in targets_for(f"file.{extension}"):
            raise ApiError(
                422,
                f"Conversion to {target_format.upper()} is not supported for every selected file.",
            )


def _validate_target(filename: str, target_format: str) -> None:
    if not targets_for(filename):
        raise ApiError(415, "This file type is not supported.")
    target_format = target_format.lower().lstrip(".")
    if target_format not in targets_for(filename):
        raise ApiError(422, "That output format is not supported for this file.")


def _new_work_dir(prefix: str = "formatflow-") -> Path:
    UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)
    return Path(tempfile.mkdtemp(prefix=prefix, dir=UPLOAD_ROOT))


def _new_work_dir_for_uploads(files: list[FileStorage]) -> Path:
    try:
        return _new_work_dir()
    except OSError as error:
        raise ApiError(503, "Temporary storage is unavailable.") from error


def _save_uploads(
    files: list[FileStorage],
    work_dir: Path,
    expected_extension: str | None = None,
) -> list[tuple[str, Path]]:
    saved = []
    total_bytes = 0
    for index, upload in enumerate(files, start=1):
        filename = _safe_filename(upload.filename)
        extension = Path(filename).suffix.lower().lstrip(".")
        if expected_extension and extension != expected_extension:
            raise ApiError(415, f"{filename} is not a PDF file.")
        if not expected_extension and not targets_for(filename):
            raise ApiError(415, f"{filename} has an unsupported file type.")

        source = work_dir / f"input-{index:03d}.{extension}"
        file_bytes = 0
        with source.open("wb") as destination:
            while True:
                chunk = upload.stream.read(UPLOAD_CHUNK_BYTES)
                if not chunk:
                    break
                file_bytes += len(chunk)
                total_bytes += len(chunk)
                if file_bytes > MAX_UPLOAD_BYTES:
                    raise ApiError(413, f"{filename} exceeds the 50 MB file limit.")
                if total_bytes > MAX_TOTAL_UPLOAD_BYTES:
                    raise ApiError(413, "The combined upload size must be 100 MB or smaller.")
                destination.write(chunk)
        try:
            validate_input_file(source, extension)
        except ConversionError:
            raise
        except INVALID_FILE_ERRORS as error:
            raise ConversionError("The file is invalid or could not be converted.") from error
        saved.append((filename, source))
    return saved


def _run_conversion(function, *args):
    return _bounded_conversion(function, *args)


def _bounded_conversion(function, *args):
    with CONVERSION_SLOTS:
        try:
            output = function(*args)
        except ConversionError:
            raise
        except INVALID_FILE_ERRORS as error:
            raise ConversionError("The file is invalid or could not be converted.") from error
    _validate_output_size(output)
    return output


def _validate_output_size(output: Path) -> None:
    if output.stat().st_size > MAX_OUTPUT_BYTES:
        raise ConversionError("Converted files are limited to 250 MB.")


def _close_uploads(files: list[FileStorage]) -> None:
    for upload in files:
        upload.close()


def _safe_filename(filename: str | None) -> str:
    return (filename or "upload").replace("\\", "/").rsplit("/", 1)[-1]


def _safe_stem(filename: str) -> str:
    stem = Path(filename).stem
    safe = "".join(character for character in stem if character.isalnum() or character in {"-", "_", "."})
    return safe[:100] or "converted"


def _output_name(filename: str, output: Path) -> str:
    return f"{_safe_stem(filename)}.{output.suffix.lower().lstrip('.')}"


def _clear_job_outputs(work_dir: Path) -> None:
    for path in work_dir.iterdir():
        if path.name.startswith("input-"):
            continue
        if path.is_dir():
            shutil.rmtree(path, ignore_errors=True)
        else:
            path.unlink(missing_ok=True)


def _file_response(
    output: Path,
    filename: str,
    cleanup_dir: Path | None = None,
):
    response = send_file(
        output,
        mimetype=output_mime_type(output),
        as_attachment=True,
        download_name=filename,
        conditional=False,
    )
    response.headers["X-Output-Filename"] = filename
    if cleanup_dir is not None:
        response.call_on_close(lambda: shutil.rmtree(cleanup_dir, ignore_errors=True))
    return response


@atexit.register
def _shutdown_job_manager() -> None:
    JOB_MANAGER.close()


if __name__ == "__main__":
    app.run(
        host=os.environ.get("FORMATFLOW_HOST", "127.0.0.1"),
        port=_environment_integer("FORMATFLOW_PORT", 8000, 1, 65535),
        threaded=True,
    )
