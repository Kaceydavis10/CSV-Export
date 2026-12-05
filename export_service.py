"""Microservice 4: Data Export Converter.

An independent HTTP/JSON microservice that converts a list of JSON records
into a downloadable CSV file or a printable PDF table. It uses only the Python
standard library, including a small built-in PDF writer.

Run it from this folder:
    py export_service.py                 (listens on http://127.0.0.1:5004)
    py export_service.py --port 6004

Endpoints (see README.md for the full communication contract):
    GET  /health  -> service status
    POST /export  -> {"format": "csv" | "pdf", "records": [{...}, ...],
                      "title": "optional PDF title", "filename": "optional-name"}
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import math
import os
import re
import sys
import traceback
import zlib
from datetime import datetime, timezone
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any
from urllib.parse import urlsplit

SERVICE_NAME = "Data Export Converter"
DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 5004
MAX_BODY_BYTES = 20 * 1024 * 1024
MAX_TITLE_LENGTH = 200
SUPPORTED_FORMATS = ("csv", "pdf")
# Browser pages may call this service only when served from this computer
# (localhost / 127.0.0.1 on any port) or opened directly from disk (Origin: null).
LOCAL_ORIGIN = re.compile(r"^https?://(localhost|127\.0\.0\.1|\[::1\])(:\d+)?$", re.IGNORECASE)


class ExportError(ValueError):
    """Invalid export request; returned to the client as HTTP 400."""


class HttpError(Exception):
    def __init__(self, status: HTTPStatus, message: str):
        super().__init__(message)
        self.status = status
        self.message = message


def format_value(value: Any) -> str:
    """Convert one JSON value to the text shown in a CSV or PDF cell."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        return str(int(value))
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, separators=(",", ":"))
    return str(value)


def _validate_records(records: Any) -> list[dict]:
    if not isinstance(records, list):
        raise ExportError("'records' must be a list of JSON objects.")
    for index, record in enumerate(records):
        if not isinstance(record, dict):
            raise ExportError(f"records[{index}] must be a JSON object.")
    return records


# ---------------------------------------------------------------------------
# CSV
# ---------------------------------------------------------------------------
# Spreadsheet programs treat cells starting with these characters as formulas.
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _csv_cell(value: Any) -> str:
    text = format_value(value)
    if isinstance(value, str) and text.startswith(FORMULA_PREFIXES):
        return "'" + text
    return text


def build_csv(records: list[dict]) -> bytes:
    """Header row = the record keys; one row per record. UTF-8 with BOM so Excel detects the encoding."""
    if not records:
        raise ExportError("'records' must contain at least one record to export as CSV.")
    keys = list(records[0])
    if not keys:
        raise ExportError("Records must have at least one key to export as CSV.")
    expected = set(keys)
    for index, record in enumerate(records[1:], start=1):
        actual = set(record)
        if actual != expected:
            details = []
            if expected - actual:
                details.append("missing " + ", ".join(sorted(map(repr, expected - actual))))
            if actual - expected:
                details.append("unexpected " + ", ".join(sorted(map(repr, actual - expected))))
            raise ExportError(f"records[{index}] keys do not match records[0] ({'; '.join(details)}).")

    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\r\n")
    writer.writerow([_csv_cell(key) for key in keys])
    for record in records:
        writer.writerow([_csv_cell(record[key]) for key in keys])
    return ("\ufeff" + buffer.getvalue()).encode("utf-8")


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
# Glyph widths (1/1000 em) of the standard PDF fonts for characters 32-126.
_HELVETICA = [
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
    1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
    667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
    333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
    556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
]
_HELVETICA_BOLD = [
    278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
    975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778,
    667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556,
    333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611,
    611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
]
# Wide Windows-1252 characters beyond ASCII (ellipsis, per mille, OE, em dash, oe, AE, ae).
_WIDE_EXTENDED = {0x85: 1000, 0x89: 1000, 0x8C: 1000, 0x97: 1000, 0x9C: 944, 0xC6: 1000, 0xE6: 889}


class _Font:
    def __init__(self, resource: bytes, ascii_widths: list[int]):
        self.resource = resource
        self.widths = [0] * 32 + ascii_widths + [667] * 129
        for code, width in _WIDE_EXTENDED.items():
            self.widths[code] = width

    def width(self, data: bytes, size: float) -> float:
        widths = self.widths
        return sum(widths[byte] for byte in data) * size / 1000


REGULAR = _Font(b"F1", _HELVETICA)
BOLD = _Font(b"F2", _HELVETICA_BOLD)

PAGE_WIDTH, PAGE_HEIGHT = 792, 612  # US Letter, landscape
MARGIN = 36
FOOTER_SPACE = 18
CELL_PADDING = 4
MAX_NATURAL_COLUMN_WIDTH = 280
_CONTROL_CHARACTERS = re.compile(r"[\x00-\x08\x0b-\x1f\x7f]")


def _pdf_text(text: str) -> bytes:
    """Encode text for the standard fonts (Windows-1252); unsupported characters become '?'."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\t", "    ")
    return _CONTROL_CHARACTERS.sub("", text).strip().encode("cp1252", errors="replace")


def _escape(data: bytes) -> bytes:
    return data.replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)")


def _wrap(data: bytes, font: _Font, size: float, max_width: float) -> list[bytes]:
    """Greedy word wrap; words wider than the column are broken between characters."""
    lines: list[bytes] = []
    space = font.width(b" ", size)
    for paragraph in data.split(b"\n"):
        current, current_width = b"", 0.0
        for word in paragraph.split(b" "):
            if not word:
                continue
            word_width = font.width(word, size)
            if word_width > max_width:
                if current:
                    lines.append(current)
                current, current_width = b"", 0.0
                for code in word:
                    char_width = font.widths[code] * size / 1000
                    if current and current_width + char_width > max_width:
                        lines.append(current)
                        current, current_width = b"", 0.0
                    current += bytes((code,))
                    current_width += char_width
            elif not current:
                current, current_width = word, word_width
            elif current_width + space + word_width <= max_width:
                current += b" " + word
                current_width += space + word_width
            else:
                lines.append(current)
                current, current_width = word, word_width
        lines.append(current)
    return lines or [b""]


def _truncate(data: bytes, font: _Font, size: float, max_width: float, force_ellipsis: bool = False) -> bytes:
    """Shorten text to fit max_width, ending it with an ellipsis when anything was cut."""
    if not force_ellipsis and font.width(data, size) <= max_width:
        return data
    while data and font.width(data + b"\x85", size) > max_width:
        data = data[:-1]
    return data + b"\x85"


def _fit_lines(lines: list[bytes], max_lines: int, font: _Font, size: float, max_width: float) -> list[bytes]:
    """Cut a cell that is taller than a whole page, ending it with an ellipsis."""
    if len(lines) <= max_lines:
        return lines
    kept = lines[:max_lines]
    kept[-1] = _truncate(kept[-1], font, size, max_width, force_ellipsis=True)
    return kept


def _column_widths(header: list[bytes], rows: list[list[bytes]], size: float, available: float) -> list[float]:
    natural = []
    for column, title in enumerate(header):
        width = BOLD.width(title, size)
        for row in rows:
            for line in row[column].split(b"\n"):
                width = max(width, REGULAR.width(line, size))
        natural.append(min(width, MAX_NATURAL_COLUMN_WIDTH) + 2 * CELL_PADDING)

    total = sum(natural)
    if total <= available:
        return [width + (available - total) * width / total for width in natural]
    floor = min(48, available / len(natural))
    base = [min(width, floor) for width in natural]
    flexible = [width - minimum for width, minimum in zip(natural, base)]
    remaining = available - sum(base)
    flexible_total = sum(flexible) or 1
    return [minimum + remaining * extra / flexible_total for minimum, extra in zip(base, flexible)]


class _Page:
    def __init__(self) -> None:
        self.ops: list[bytes] = []

    def text(self, font: _Font, size: float, x: float, y: float, data: bytes, gray: float = 0) -> None:
        self.ops.append(
            b"%.3f g BT /%s %.2f Tf %.2f %.2f Td (%s) Tj ET\n" % (gray, font.resource, size, x, y, _escape(data))
        )

    def fill(self, x: float, y: float, width: float, height: float, rgb: tuple[float, float, float]) -> None:
        self.ops.append(b"%.3f %.3f %.3f rg %.2f %.2f %.2f %.2f re f\n" % (*rgb, x, y, width, height))

    def stroke(self, x: float, y: float, width: float, height: float) -> None:
        self.ops.append(b"0.78 G 0.5 w %.2f %.2f %.2f %.2f re S\n" % (x, y, width, height))


def build_pdf(records: list[dict], title: str, generated_at: datetime | None = None) -> bytes:
    """Lay out the title and a table of every record across as many pages as needed."""
    generated_at = generated_at or datetime.now().astimezone()
    columns: list[str] = []
    seen: set[str] = set()
    for record in records:
        for key in record:
            if key not in seen:
                seen.add(key)
                columns.append(key)

    count = len(columns)
    size = 9.0 if count <= 6 else 8.0 if count <= 10 else 7.0
    line_height = size * 1.25
    baseline_offset = CELL_PADDING + size * 0.88
    content_width = PAGE_WIDTH - 2 * MARGIN
    top = PAGE_HEIGHT - MARGIN
    bottom = MARGIN + FOOTER_SPACE

    pages: list[_Page] = [_Page()]
    page = pages[0]
    y = top

    # Title block (first page only).
    title_bytes = _pdf_text(title) or b"Data Export"
    for line in _wrap(title_bytes, BOLD, 16, content_width):
        page.text(BOLD, 16, MARGIN, y - 16, line)
        y -= 20
    noun = "record" if len(records) == 1 else "records"
    subtitle = f"{len(records):,} {noun} \u2022 Generated {generated_at.strftime('%B %d, %Y at %I:%M %p')}"
    page.text(REGULAR, 9, MARGIN, y - 12, _pdf_text(subtitle), gray=0.4)
    y -= 26

    if not columns:
        page.text(REGULAR, 10, MARGIN, y - 12, b"There are no records to display.", gray=0.3)
    else:
        header = [_pdf_text(str(column)) for column in columns]
        rows = [[_pdf_text(format_value(record.get(column))) for column in columns] for record in records]
        widths = _column_widths(header, rows, size, content_width)
        inner = [width - 2 * CELL_PADDING for width in widths]
        x_positions = [MARGIN + sum(widths[:index]) for index in range(count)]

        header_lines = [_wrap(text, BOLD, size, inner[i]) for i, text in enumerate(header)]
        header_height = max(map(len, header_lines)) * line_height + 2 * CELL_PADDING
        max_lines = max(1, int((top - bottom - header_height - 2 * CELL_PADDING) // line_height))

        def draw_row(cell_lines: list[list[bytes]], height: float, font: _Font, shade) -> None:
            nonlocal y
            if shade:
                page.fill(MARGIN, y - height, content_width, height, shade)
            for column, lines in enumerate(cell_lines):
                x = x_positions[column]
                page.stroke(x, y - height, widths[column], height)
                for number, line in enumerate(lines):
                    if line:
                        page.text(font, size, x + CELL_PADDING, y - baseline_offset - number * line_height, line)
            y -= height

        draw_row(header_lines, header_height, BOLD, (0.89, 0.93, 1.0))
        for index, row in enumerate(rows):
            cell_lines = [_fit_lines(_wrap(text, REGULAR, size, inner[i]), max_lines, REGULAR, size, inner[i])
                          for i, text in enumerate(row)]
            height = max(map(len, cell_lines)) * line_height + 2 * CELL_PADDING
            if y - height < bottom:
                page = _Page()
                pages.append(page)
                y = top
                draw_row(header_lines, header_height, BOLD, (0.89, 0.93, 1.0))
            draw_row(cell_lines, height, REGULAR, (0.965, 0.97, 0.98) if index % 2 else None)

    footer_title = _truncate(title_bytes.split(b"\n")[0], REGULAR, 8, content_width / 2)
    for number, current in enumerate(pages, start=1):
        label = b"Page %d of %d" % (number, len(pages))
        current.text(REGULAR, 8, MARGIN, MARGIN, footer_title, gray=0.45)
        current.text(REGULAR, 8, PAGE_WIDTH - MARGIN - REGULAR.width(label, 8), MARGIN, label, gray=0.45)

    return _assemble_pdf([b"".join(current.ops) for current in pages], title, generated_at)


def _pdf_text_string(text: str) -> bytes:
    """A PDF text string (UTF-16BE hex) for document metadata such as the title."""
    return b"<FEFF" + text.encode("utf-16-be").hex().upper().encode("ascii") + b">"


def _assemble_pdf(page_streams: list[bytes], title: str, generated_at: datetime) -> bytes:
    created = generated_at.astimezone(timezone.utc).strftime("D:%Y%m%d%H%M%SZ").encode("ascii")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"",  # page tree, filled in below
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
        b"<< /Title " + _pdf_text_string(title) + b" /Producer (" + SERVICE_NAME.encode("ascii")
        + b") /CreationDate (" + created + b") >>",
    ]
    page_ids = []
    for stream in page_streams:
        compressed = zlib.compress(stream)
        page_ids.append(len(objects) + 1)
        objects.append(
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %d %d] "
            b"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents %d 0 R >>"
            % (PAGE_WIDTH, PAGE_HEIGHT, len(objects) + 2)
        )
        objects.append(b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(compressed) + compressed + b"\nendstream")
    kids = b" ".join(b"%d 0 R" % page_id for page_id in page_ids)
    objects[1] = b"<< /Type /Pages /Kids [" + kids + b"] /Count %d >>" % len(page_ids)

    output = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for number, body in enumerate(objects, start=1):
        offsets.append(len(output))
        output += b"%d 0 obj\n" % number + body + b"\nendobj\n"
    xref_offset = len(output)
    output += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
    output += b"".join(b"%010d 00000 n \n" % offset for offset in offsets)
    output += b"trailer\n<< /Size %d /Root 1 0 R /Info 5 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (
        len(objects) + 1,
        xref_offset,
    )
    return bytes(output)


# ---------------------------------------------------------------------------
# Request handling
# ---------------------------------------------------------------------------
def _safe_filename(value: Any, extension: str) -> str:
    name = value if isinstance(value, str) else ""
    if name.lower().endswith("." + extension):
        name = name[: -len(extension) - 1]
    name = re.sub(r"[^A-Za-z0-9._-]+", "-", name).strip(".-")[:100]
    return f"{name or 'export'}.{extension}"


def create_export(payload: dict) -> tuple[bytes, str, str]:
    """Return (file bytes, content type, file name) for a POST /export request."""
    export_format = payload.get("format")
    export_format = export_format.strip().lower() if isinstance(export_format, str) else export_format
    if export_format not in SUPPORTED_FORMATS:
        raise ExportError(f"'format' must be one of: {', '.join(SUPPORTED_FORMATS)}.")
    records = _validate_records(payload.get("records"))

    if export_format == "csv":
        return build_csv(records), "text/csv; charset=utf-8", _safe_filename(payload.get("filename"), "csv")

    title = payload.get("title")
    if title is None or (isinstance(title, str) and not title.strip()):
        title = "Data Export"
    if not isinstance(title, str):
        raise ExportError("'title' must be text.")
    if len(title) > MAX_TITLE_LENGTH:
        raise ExportError(f"'title' cannot be longer than {MAX_TITLE_LENGTH} characters.")
    return build_pdf(records, title.strip()), "application/pdf", _safe_filename(payload.get("filename"), "pdf")


class ExportRequestHandler(BaseHTTPRequestHandler):
    server_version = "DataExportConverter/1.0"

    def do_OPTIONS(self) -> None:
        self._send(HTTPStatus.NO_CONTENT, b"", None)

    def do_GET(self) -> None:
        path = self._path()
        if path == "/health":
            self._send_json(HTTPStatus.OK, {"status": "ok", "service": SERVICE_NAME, "formats": list(SUPPORTED_FORMATS)})
        elif path == "/export":
            self._send_json(HTTPStatus.METHOD_NOT_ALLOWED, {"error": "Use POST for /export."})
        else:
            self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint {path}."})

    def do_POST(self) -> None:
        path = self._path()
        if path != "/export":
            status = HTTPStatus.METHOD_NOT_ALLOWED if path == "/health" else HTTPStatus.NOT_FOUND
            self._send_json(status, {"error": f"POST is not supported for {path}."})
            return
        try:
            body, content_type, filename = create_export(self._read_json_object())
        except HttpError as error:
            self._send_json(error.status, {"error": error.message})
        except ExportError as error:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(error)})
        except Exception:
            traceback.print_exc()
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": "Unexpected server error."})
        else:
            self._send(HTTPStatus.OK, body, content_type, {"Content-Disposition": f'attachment; filename="{filename}"'})

    def _path(self) -> str:
        return urlsplit(self.path).path.rstrip("/") or "/"

    def _read_json_object(self) -> dict:
        length_header = self.headers.get("Content-Length")
        if length_header is None:
            raise HttpError(HTTPStatus.LENGTH_REQUIRED, "A Content-Length header is required.")
        try:
            length = int(length_header)
        except ValueError:
            raise HttpError(HTTPStatus.BAD_REQUEST, "Invalid Content-Length header.") from None
        if length < 0:
            raise HttpError(HTTPStatus.BAD_REQUEST, "Invalid Content-Length header.")
        if length > MAX_BODY_BYTES:
            raise HttpError(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, "Request body is too large.")
        raw = self.rfile.read(length)
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, ValueError, RecursionError):
            raise HttpError(HTTPStatus.BAD_REQUEST, "Request body must be valid UTF-8 JSON.") from None
        if not isinstance(payload, dict):
            raise HttpError(HTTPStatus.BAD_REQUEST, "Request body must be a JSON object.")
        return payload

    def _send_json(self, status: HTTPStatus, payload: dict) -> None:
        self._send(status, json.dumps(payload, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def _send(self, status: HTTPStatus, body: bytes, content_type: str | None, headers: dict | None = None) -> None:
        self.send_response(status)
        self._send_cors_headers()
        if content_type:
            self.send_header("Content-Type", content_type)
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _send_cors_headers(self) -> None:
        self.send_header("Vary", "Origin")
        origin = self.headers.get("Origin")
        if origin and (origin == "null" or LOCAL_ORIGIN.match(origin)):
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Access-Control-Expose-Headers", "Content-Disposition")
            if self.command == "OPTIONS":
                self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
                self.send_header("Access-Control-Allow-Headers", "Content-Type")
                self.send_header("Access-Control-Allow-Private-Network", "true")
                self.send_header("Access-Control-Max-Age", "600")

    def log_message(self, format: str, *args: Any) -> None:
        if not getattr(self.server, "quiet", False):
            sys.stderr.write(f"[{SERVICE_NAME}] {self.address_string()} - {format % args}\n")


class ServiceHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    # On Windows SO_REUSEADDR lets a second process bind the same port; disable it there.
    allow_reuse_address = os.name != "nt"


def build_server(host: str = DEFAULT_HOST, port: int = DEFAULT_PORT, quiet: bool = False) -> ServiceHTTPServer:
    server = ServiceHTTPServer((host, port), ExportRequestHandler)
    server.quiet = quiet
    return server


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=f"Run the {SERVICE_NAME} microservice.")
    parser.add_argument("--host", default=DEFAULT_HOST, help=f"interface to listen on (default {DEFAULT_HOST})")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help=f"port to listen on (default {DEFAULT_PORT})")
    parser.add_argument("--quiet", action="store_true", help="do not print each request")
    args = parser.parse_args(argv)
    try:
        server = build_server(args.host, args.port, args.quiet)
    except OSError as error:
        print(f"{SERVICE_NAME} could not start on {args.host}:{args.port}: {error}", file=sys.stderr)
        return 1
    print(f"{SERVICE_NAME} listening on http://{args.host}:{args.port}  (press Ctrl+C to stop)", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        print(f"{SERVICE_NAME} stopped.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
