import csv
import json
import shutil
import subprocess
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import pymupdf
from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from openpyxl.cell import WriteOnlyCell
from pdf2docx import Converter

MAX_PDF_PAGES = 500
MAX_IMAGE_PIXELS = 40_000_000
MAX_IMAGE_DIMENSION = 10_000
MAX_PDF_RENDER_PIXELS = 100_000_000
MAX_DATA_ROWS = 100_000
MAX_STRUCTURED_DATA_BYTES = 10 * 1024 * 1024
MAX_ARCHIVE_UNCOMPRESSED_BYTES = 250 * 1024 * 1024


class ConversionError(Exception):
    """Raised when an input cannot be converted to the requested format."""


class LibreOfficeUnavailableError(ConversionError):
    """Raised when a conversion requiring LibreOffice cannot be performed."""


TARGET_FORMATS = {
    "pdf": ["docx", "txt", "png", "jpg"],
    "docx": ["pdf", "txt"],
    "csv": ["xlsx", "json", "xml"],
    "xlsx": ["csv", "json", "xml"],
    "json": ["csv", "xlsx", "xml"],
    "xml": ["csv", "xlsx", "json"],
}
IMAGE_FORMATS = {"bmp", "gif", "jpeg", "jpg", "png", "tif", "tiff", "webp"}
IMAGE_TARGETS = ["bmp", "jpg", "png", "tiff", "webp", "pdf"]
MIME_TYPES = {
    "bmp": "image/bmp",
    "csv": "text/csv; charset=utf-8",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "gif": "image/gif",
    "json": "application/json",
    "jpeg": "image/jpeg",
    "jpg": "image/jpeg",
    "pdf": "application/pdf",
    "png": "image/png",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "txt": "text/plain; charset=utf-8",
    "webp": "image/webp",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "xml": "application/xml; charset=utf-8",
    "zip": "application/zip",
}


def targets_for(filename: str) -> list[str]:
    extension = Path(filename).suffix.lower().lstrip(".")
    if extension in IMAGE_FORMATS:
        return IMAGE_TARGETS
    return TARGET_FORMATS.get(extension, [])


def output_mime_type(output_path: Path) -> str:
    return MIME_TYPES.get(output_path.suffix.lower().lstrip("."), "application/octet-stream")


def validate_input_file(source: Path, source_format: str) -> None:
    if source.stat().st_size == 0:
        raise ConversionError("The uploaded file is empty.")
    if source_format == "pdf":
        with source.open("rb") as stream:
            if b"%PDF-" not in stream.read(1024):
                raise ConversionError("The file content does not match a PDF.")
        with pymupdf.open(source) as document:
            if document.needs_pass:
                raise ConversionError("Password-protected PDFs are not supported.")
            _validate_pdf_page_count(document.page_count)
        return
    if source_format in IMAGE_FORMATS:
        expected_formats = {
            "jpg": {"JPEG"},
            "jpeg": {"JPEG"},
            "tif": {"TIFF"},
            "tiff": {"TIFF"},
        }
        try:
            with Image.open(source) as image:
                allowed = expected_formats.get(source_format, {source_format.upper()})
                if image.format not in allowed:
                    raise ConversionError("The file content does not match its image extension.")
                if image.width * image.height > MAX_IMAGE_PIXELS:
                    raise ConversionError(f"Images are limited to {MAX_IMAGE_PIXELS:,} pixels.")
                image.verify()
        except Image.DecompressionBombError as error:
            raise ConversionError(f"Images are limited to {MAX_IMAGE_PIXELS:,} pixels.") from error
        return
    if source_format in {"docx", "xlsx"}:
        required_files = (
            {"[Content_Types].xml", "word/document.xml"}
            if source_format == "docx"
            else {"[Content_Types].xml", "xl/workbook.xml"}
        )
        try:
            with ZipFile(source) as archive:
                entries = archive.infolist()
                if len(entries) > 5000:
                    raise ConversionError("Office files may not contain more than 5,000 archive entries.")
                expanded_bytes = sum(entry.file_size for entry in entries)
                if expanded_bytes > MAX_ARCHIVE_UNCOMPRESSED_BYTES:
                    raise ConversionError("The expanded Office document exceeds the 250 MB safety limit.")
                if any(
                    entry.file_size > 1024 * 1024
                    and entry.compress_size > 0
                    and entry.file_size / entry.compress_size > 200
                    for entry in entries
                ):
                    raise ConversionError("The Office document has a suspicious compression ratio.")
                if not required_files.issubset(archive.namelist()):
                    raise ConversionError(f"The file content does not match a {source_format.upper()} document.")
        except BadZipFile as error:
            raise ConversionError(f"The {source_format.upper()} file is not a valid Office document.") from error
    if source_format in {"json", "xml"} and source.stat().st_size > MAX_STRUCTURED_DATA_BYTES:
        raise ConversionError("JSON and XML files are limited to 10 MB.")


def convert_file(
    source: Path,
    target_format: str,
    output_dir: Path,
    image_width: int | None = None,
    image_height: int | None = None,
    keep_aspect_ratio: bool = True,
) -> Path:
    source_format = source.suffix.lower().lstrip(".")
    target_format = target_format.lower().lstrip(".")
    if image_width is not None or image_height is not None:
        if source_format not in IMAGE_FORMATS:
            raise ConversionError("Custom dimensions are only supported for image files.")
        if any(
            dimension is not None
            and (not 1 <= dimension <= MAX_IMAGE_DIMENSION)
            for dimension in (image_width, image_height)
        ):
            raise ConversionError(
                f"Image dimensions must be between 1 and {MAX_IMAGE_DIMENSION:,} pixels."
            )
    if target_format not in targets_for(source.name):
        raise ConversionError(
            f"Conversion from {source_format or 'this file'} to {target_format} is not supported."
        )

    output = output_dir / f"converted.{target_format}"
    if source_format == "pdf":
        return _convert_pdf(source, target_format, output, output_dir)
    if source_format == "docx":
        return _convert_docx(source, target_format, output, output_dir)
    if source_format in IMAGE_FORMATS:
        return _convert_image(
            source,
            target_format,
            output,
            image_width,
            image_height,
            keep_aspect_ratio,
        )
    if source_format == "csv" and target_format == "xlsx":
        return _csv_to_xlsx(source, output)
    if source_format == "xlsx" and target_format == "csv":
        return _xlsx_to_csv(source, output)
    if source_format in {"csv", "xlsx", "json", "xml"}:
        headers, rows = _read_data(source, source_format)
        if target_format in {"json", "xml"}:
            records = _rows_to_records(headers, rows)
            if target_format == "json":
                output.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
            else:
                _write_xml(records, output)
            return output
        if source_format in {"json", "xml"}:
            if target_format == "csv":
                _write_csv(headers, rows, output)
            elif target_format == "xlsx":
                _write_xlsx(headers, rows, output)
            return output
    raise ConversionError("This file type is not supported.")


def merge_pdfs(sources: list[Path], output: Path) -> Path:
    merged = pymupdf.open()
    try:
        for source in sources:
            with pymupdf.open(source) as document:
                if not document.is_pdf or document.page_count == 0:
                    raise ConversionError(f"{source.name} is not a valid, non-empty PDF.")
                if merged.page_count + document.page_count > MAX_PDF_PAGES:
                    raise ConversionError(f"Merged PDFs may not exceed {MAX_PDF_PAGES} pages.")
                merged.insert_pdf(document)
        if merged.page_count == 0:
            raise ConversionError("At least one PDF page is required.")
        merged.save(output, garbage=4, deflate=True)
    finally:
        merged.close()
    return output


def split_pdf(source: Path, output_dir: Path) -> Path:
    archive_path = output_dir / "split-pages.zip"
    pages_dir = output_dir / "split-pages"
    pages_dir.mkdir()
    with pymupdf.open(source) as document:
        if not document.is_pdf or document.page_count == 0:
            raise ConversionError("This is not a valid, non-empty PDF.")
        _validate_pdf_page_count(document.page_count)
        for index, page in enumerate(document, start=1):
            page_document = pymupdf.open()
            try:
                page_document.insert_pdf(document, from_page=index - 1, to_page=index - 1)
                page_document.save(pages_dir / f"page-{index:03d}.pdf", garbage=4, deflate=True)
            finally:
                page_document.close()

    with zipfile.ZipFile(archive_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for page_path in sorted(pages_dir.glob("*.pdf")):
            archive.write(page_path, page_path.name)
    return archive_path


def compress_pdf(source: Path, output: Path) -> Path:
    with pymupdf.open(source) as document:
        if not document.is_pdf or document.page_count == 0:
            raise ConversionError("This is not a valid, non-empty PDF.")
        _validate_pdf_page_count(document.page_count)
        document.save(
            output,
            garbage=4,
            deflate=True,
            deflate_fonts=True,
            deflate_images=True,
            clean=True,
        )
    return output


def _read_data(source: Path, source_format: str) -> tuple[list[str], list[list[object]]]:
    if source_format == "csv":
        try:
            with source.open("r", encoding="utf-8-sig", newline="") as csv_file:
                table = []
                for row_number, row in enumerate(csv.reader(csv_file), start=1):
                    if row_number > MAX_DATA_ROWS + 1:
                        raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
                    table.append(row)
        except (UnicodeDecodeError, csv.Error) as error:
            raise ConversionError("CSV files must be valid UTF-8 with properly quoted rows.") from error
        return _split_table(table)
    if source_format == "xlsx":
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            table = []
            for row_number, row in enumerate(workbook.active.iter_rows(values_only=True), start=1):
                if row_number > MAX_DATA_ROWS + 1:
                    raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
                table.append(list(row))
            return _split_table(table)
        finally:
            workbook.close()
    if source_format == "json":
        try:
            payload = json.loads(source.read_text(encoding="utf-8-sig"))
        except (UnicodeDecodeError, json.JSONDecodeError) as error:
            raise ConversionError("The JSON file is not valid UTF-8 JSON.") from error
        if not isinstance(payload, list) or any(not isinstance(item, dict) for item in payload):
            raise ConversionError("JSON input must be an array of objects, such as [{\"name\":\"Ada\"}].")
        if len(payload) > MAX_DATA_ROWS:
            raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
        headers = list(dict.fromkeys(str(key) for item in payload for key in item))
        return headers, [
            [_json_cell(item.get(header, "")) for header in headers]
            for item in payload
        ]
    records = _read_xml(source)
    headers = list(dict.fromkeys(key for record in records for key in record))
    return headers, [[record.get(header, "") for header in headers] for record in records]


def _split_table(table: list[list[object]]) -> tuple[list[str], list[list[object]]]:
    if not table:
        return [], []
    headers = [str(value) if value is not None else "" for value in table[0]]
    rows = [list(row) for row in table[1:]]
    width = len(headers)
    return headers, [row[:width] + [""] * max(0, width - len(row)) for row in rows]


def _rows_to_records(headers: list[str], rows: list[list[object]]) -> list[dict[str, object]]:
    unique_headers: list[str] = []
    counts: dict[str, int] = {}
    for index, header in enumerate(headers):
        name = header or f"column_{index + 1}"
        counts[name] = counts.get(name, 0) + 1
        unique_headers.append(name if counts[name] == 1 else f"{name}_{counts[name]}")
    return [
        {
            header: (value.isoformat() if hasattr(value, "isoformat") else value)
            for header, value in zip(unique_headers, row)
        }
        for row in rows
    ]


def _json_cell(value: object) -> object:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def _read_xml(source: Path) -> list[dict[str, str]]:
    try:
        root = ET.fromstring(source.read_text(encoding="utf-8-sig"))
    except (UnicodeDecodeError, ET.ParseError) as error:
        raise ConversionError("The XML file is not valid UTF-8 XML.") from error
    if root.tag != "table":
        raise ConversionError("XML input must use the FormatFlow table structure.")
    records = []
    for row in root.findall("row"):
        if len(records) >= MAX_DATA_ROWS:
            raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
        record: dict[str, str] = {}
        for field in row.findall("field"):
            name = field.get("name")
            if not name:
                raise ConversionError("Every XML field must have a name attribute.")
            record[name] = field.text or ""
        records.append(record)
    return records


def _write_xml(records: list[dict[str, object]], output: Path) -> None:
    root = ET.Element("table")
    for record in records:
        row = ET.SubElement(root, "row")
        for name, value in record.items():
            field = ET.SubElement(row, "field", {"name": str(name)})
            field.text = "" if value is None else str(value)
    ET.indent(root, space="  ")
    output.write_text(
        '<?xml version="1.0" encoding="utf-8"?>\n'
        + ET.tostring(root, encoding="unicode")
        + "\n",
        encoding="utf-8",
    )


def _write_csv(headers: list[str], rows: list[list[object]], output: Path) -> None:
    with output.open("w", encoding="utf-8-sig", newline="") as csv_file:
        writer = csv.writer(csv_file)
        if headers:
            writer.writerow(headers)
        writer.writerows(rows)


def _write_xlsx(headers: list[str], rows: list[list[object]], output: Path) -> None:
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Sheet1")
    if headers:
        header_cells = []
        for value in headers:
            cell = WriteOnlyCell(sheet, value=value)
            if value.startswith("="):
                cell.data_type = "s"
            header_cells.append(cell)
        sheet.append(header_cells)
    for row in rows:
        cells = []
        for value in row:
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"
            cells.append(cell)
        sheet.append(cells)
    workbook.save(output)


def _convert_pdf(source: Path, target_format: str, output: Path, output_dir: Path) -> Path:
    if target_format == "txt":
        with pymupdf.open(source) as document:
            _validate_pdf_page_count(document.page_count)
            output.write_text(
                "\n\n".join(page.get_text() for page in document), encoding="utf-8"
            )
        return output
    if target_format == "docx":
        converter = Converter(str(source))
        try:
            converter.convert(str(output))
        finally:
            converter.close()
        return output
    return _pdf_to_images(source, target_format, output, output_dir)


def _pdf_to_images(source: Path, target_format: str, output: Path, output_dir: Path) -> Path:
    extension = "png" if target_format == "png" else "jpg"
    with pymupdf.open(source) as document:
        _validate_pdf_page_count(document.page_count)
        if len(document) == 1:
            _validate_render_size(document[0])
            pixmap = document[0].get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
            pixmap.save(str(output.with_suffix(f".{extension}")))
            return output.with_suffix(f".{extension}")

        total_pixels = 0
        for page in document:
            total_pixels += _validate_render_size(page)
            if total_pixels > MAX_PDF_RENDER_PIXELS:
                raise ConversionError(
                    f"PDF image conversion is limited to {MAX_PDF_RENDER_PIXELS:,} total pixels."
                )

        pages_dir = output_dir / "pages"
        pages_dir.mkdir()
        for index, page in enumerate(document, start=1):
            pixmap = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
            pixmap.save(str(pages_dir / f"page-{index:03d}.{extension}"))

    archive = output.with_suffix(".zip")
    with zipfile.ZipFile(archive, "w", compression=zipfile.ZIP_DEFLATED) as bundle:
        for image_path in sorted(pages_dir.iterdir()):
            bundle.write(image_path, image_path.name)
    return archive


def _convert_docx(source: Path, target_format: str, output: Path, output_dir: Path) -> Path:
    if target_format == "txt":
        document = Document(source)
        paragraphs = [paragraph.text for paragraph in document.paragraphs]
        output.write_text("\n".join(paragraphs), encoding="utf-8")
        return output

    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if executable is None:
        raise LibreOfficeUnavailableError(
            "DOCX-to-PDF conversion requires LibreOffice. Install it and ensure soffice is on PATH."
        )
    profile_dir = output_dir / "libreoffice-profile"
    profile_dir.mkdir(exist_ok=True)
    try:
        result = subprocess.run(
            [
                executable,
                "--headless",
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_dir),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
    except subprocess.TimeoutExpired as error:
        raise ConversionError("LibreOffice timed out while converting this document.") from error

    converted = output_dir / f"{source.stem}.pdf"
    if result.returncode != 0 or not converted.is_file():
        details = result.stderr.strip() or result.stdout.strip()
        raise ConversionError(details or "LibreOffice could not convert this document.")
    if converted != output:
        converted.replace(output)
    return output


def _convert_image(
    source: Path,
    target_format: str,
    output: Path,
    image_width: int | None = None,
    image_height: int | None = None,
    keep_aspect_ratio: bool = True,
) -> Path:
    with Image.open(source) as image:
        if image_width is not None or image_height is not None:
            image = _resize_image(image, image_width, image_height, keep_aspect_ratio)
        if target_format == "pdf":
            image.convert("RGB").save(output, "PDF", resolution=150)
            return output

        save_format = "JPEG" if target_format in {"jpg", "jpeg"} else target_format.upper()
        if save_format == "JPEG" and image.mode not in {"RGB", "L"}:
            image = image.convert("RGB")
        image.save(output, format=save_format)
    return output


def _resize_image(
    image: Image.Image,
    width: int | None,
    height: int | None,
    keep_aspect_ratio: bool,
) -> Image.Image:
    if width is None and height is None:
        return image.copy()
    if width is None:
        width = max(1, round(image.width * height / image.height))
    if height is None:
        height = max(1, round(image.height * width / image.width))

    if keep_aspect_ratio and image.width and image.height:
        scale = min(width / image.width, height / image.height)
        size = (
            max(1, round(image.width * scale)),
            max(1, round(image.height * scale)),
        )
    else:
        size = (width, height)

    if max(size) > MAX_IMAGE_DIMENSION or size[0] * size[1] > MAX_IMAGE_PIXELS:
        raise ConversionError(
            f"Resized images are limited to {MAX_IMAGE_DIMENSION:,} pixels per side "
            f"and {MAX_IMAGE_PIXELS:,} pixels total."
        )
    if size == image.size:
        return image.copy()
    return image.resize(size, Image.Resampling.LANCZOS)


def _csv_to_xlsx(source: Path, output: Path) -> Path:
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Sheet1")
    try:
        with source.open("r", encoding="utf-8-sig", newline="") as csv_file:
            for row_number, row in enumerate(csv.reader(csv_file), start=1):
                if row_number > MAX_DATA_ROWS + 1:
                    raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
                cells = []
                for value in row:
                    cell = WriteOnlyCell(sheet, value=value)
                    if value.startswith("="):
                        cell.data_type = "s"
                    cells.append(cell)
                sheet.append(cells)
    except (UnicodeDecodeError, csv.Error) as error:
        raise ConversionError("CSV files must be valid UTF-8 with properly quoted rows.") from error
    workbook.save(output)
    return output


def _xlsx_to_csv(source: Path, output: Path) -> Path:
    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        with output.open("w", encoding="utf-8-sig", newline="") as csv_file:
            writer = csv.writer(csv_file)
            for row_number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                if row_number > MAX_DATA_ROWS + 1:
                    raise ConversionError(f"Tabular files are limited to {MAX_DATA_ROWS:,} data rows.")
                writer.writerow(["" if value is None else value for value in row])
    finally:
        workbook.close()
    return output


def _validate_pdf_page_count(page_count: int) -> None:
    if page_count < 1 or page_count > MAX_PDF_PAGES:
        raise ConversionError(f"PDFs must contain between 1 and {MAX_PDF_PAGES} pages.")


def _validate_render_size(page) -> int:
    pixels = int(page.rect.width * 2 * page.rect.height * 2)
    if pixels > MAX_IMAGE_PIXELS:
        raise ConversionError(f"Rendered PDF pages are limited to {MAX_IMAGE_PIXELS:,} pixels.")
    return pixels
