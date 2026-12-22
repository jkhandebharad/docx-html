"""A small local web UI: upload a .docx to get HTML, or the HTML to get a .docx.

Runs on this machine only (127.0.0.1); files are converted in memory and
never stored or sent anywhere else.
"""
import io
import json
import os
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import compare_packages, coverage_report, docx_to_html, html_to_docx, write_docx
from .package import load
from .ui import PAGE

MAX_UPLOAD = 200 * 1024 * 1024

def convert_to_html(data, name):
    suffix = os.path.splitext(name)[1] or ".docx"
    with tempfile.NamedTemporaryFile(suffix=suffix) as f:
        f.write(data)
        f.flush()
        parts = load(f.name)
    html, stats = docx_to_html(parts)
    differences = compare_packages(parts, html_to_docx(html)[0])
    return {"html": html, "coverage": coverage_report(stats),
            "lossless": not differences, "differences": differences}


def convert_to_docx(data):
    parts, warnings = html_to_docx(data)
    if not parts:
        raise ValueError("this HTML was not produced by docx-html (no embedded document found)")
    buffer = io.BytesIO()
    write_docx(parts, buffer)
    return buffer.getvalue(), warnings


class Handler(BaseHTTPRequestHandler):
    def _send(self, status, body, content_type, headers=()):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        for key, value in headers:
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.split("?")[0] == "/":
            self._send(200, PAGE.encode("utf-8"), "text/html; charset=utf-8")
        else:
            self._send(404, b"not found", "text/plain")

    def do_POST(self):
        from urllib.parse import parse_qs, quote, urlsplit
        url = urlsplit(self.path)
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 < length <= MAX_UPLOAD:
            return self._send(400, b"empty or too large upload", "text/plain")
        data = self.rfile.read(length)
        name = os.path.basename(parse_qs(url.query).get("name", ["file"])[0])
        try:
            if url.path == "/api/to-html":
                body = json.dumps(convert_to_html(data, name)).encode("utf-8")
                self._send(200, body, "application/json")
            elif url.path == "/api/to-docx":
                docx, warnings = convert_to_docx(data)
                self._send(200, docx, "application/vnd.openxmlformats-officedocument"
                           ".wordprocessingml.document",
                           [("X-Warnings", quote(json.dumps(warnings[:50])))])
            else:
                self._send(404, b"not found", "text/plain")
        except Exception as error:                      # report bad input to the page
            self._send(400, ("%s: %s" % (type(error).__name__, error)).encode("utf-8"),
                       "text/plain; charset=utf-8")

    def log_message(self, *args):
        pass


def serve(port=8765):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print("docx-html UI running at http://127.0.0.1:%d  (Ctrl+C to stop)" % port)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
