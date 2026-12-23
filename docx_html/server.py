"""A small local web UI: upload a .docx to get HTML, or the HTML to get a .docx.

Runs on this machine only (127.0.0.1); files are converted in memory and
never stored or sent anywhere else.
"""
import base64
import io
import json
import os
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import (INSTRUCTIONS, Editor, compare_packages, coverage_report, docx_to_html, docx_to_plain_html,
               html_to_docx, plain_html_to_docx, write_docx)
from .package import load
from .ui import PAGE

MAX_UPLOAD = 200 * 1024 * 1024

def _load(data, name):
    suffix = os.path.splitext(name)[1] or ".docx"
    with tempfile.TemporaryDirectory() as folder:
        path = os.path.join(folder, "upload" + suffix)
        with open(path, "wb") as f:     # closed before load(): Windows cannot reopen an open temp file
            f.write(data)
        return load(path)


def convert_to_html(data, name, plain=False):
    parts = _load(data, name)
    if plain:
        html, notes = docx_to_plain_html(parts)
        return {"html": html, "plain": True, "notes": notes}
    html, stats = docx_to_html(parts)
    differences = compare_packages(parts, html_to_docx(html)[0])
    return {"html": html, "plain": False, "coverage": coverage_report(stats),
            "lossless": not differences, "differences": differences}


def convert_to_docx(data, template=None, template_name="template.docx"):
    """template: bytes of the Word file that plain HTML takes its look from."""
    parts, warnings = html_to_docx(data)
    if not parts:
        if template is None:
            raise ValueError("this is plain HTML, so also choose the Word file to take the "
                             "header, footer and styles from")
        parts, warnings = plain_html_to_docx(data, _load(template, template_name))
    buffer = io.BytesIO()
    write_docx(parts, buffer)
    return buffer.getvalue(), warnings


def view_by_ids(data, name, request):
    """request: {"section": id or null, "find": text or null}"""
    doc = Editor(_load(data, name))
    return {"doc": doc.version, "blocks": len(doc.blocks), "outline": doc.outline(),
            "found": doc.find(request["find"])[:200] if request.get("find") else [],
            "html": doc.view(section=request.get("section") or None),
            "instructions": INSTRUCTIONS}


def edit_by_ids(data, name, request):
    """request: {"edits": JSON text or list, "partial": bool}. The new document
    is left out if an edit was rejected, unless partial is set."""
    doc = Editor(_load(data, name))
    results = doc.apply(request.get("edits"))
    docx = None
    if any(r["ok"] for r in results) and (request.get("partial") or all(r["ok"] for r in results)):
        buffer = io.BytesIO()
        write_docx(doc.save(), buffer)
        docx = base64.b64encode(buffer.getvalue()).decode("ascii")
    return {"results": results, "docx": docx}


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
                plain = parse_qs(url.query).get("mode") == ["plain"]
                body = json.dumps(convert_to_html(data, name, plain)).encode("utf-8")
                self._send(200, body, "application/json")
            elif url.path == "/api/to-docx":
                template = parse_qs(url.query).get("template")
                if template:        # body = 8-byte length of the HTML, the HTML, the template
                    size = int.from_bytes(data[:8], "big")
                    docx, warnings = convert_to_docx(data[8:8 + size], data[8 + size:],
                                                     os.path.basename(template[0]))
                else:
                    docx, warnings = convert_to_docx(data)
                self._send(200, docx, "application/vnd.openxmlformats-officedocument"
                           ".wordprocessingml.document",
                           [("X-Warnings", quote(json.dumps(warnings[:50])))])
            elif url.path in ("/api/ids/view", "/api/ids/edit"):
                size = int.from_bytes(data[:8], "big")      # as above: length, request, document
                work = view_by_ids if url.path.endswith("view") else edit_by_ids
                body = json.dumps(work(data[8 + size:], name, json.loads(data[8:8 + size])))
                self._send(200, body.encode("utf-8"), "application/json")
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
