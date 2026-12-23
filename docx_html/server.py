"""A small local web UI: upload a .docx to get HTML, or the HTML to get a .docx.

Runs on this machine only (127.0.0.1); files are converted in memory and never
stored. Only the chat (/chat) sends anything out: the documents of a chat go to
the Claude API.
"""
import base64
import io
import json
import os
import queue
import re
import secrets
import tempfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import (INSTRUCTIONS, Editor, compare_packages, coverage_report, docx_to_html, docx_to_plain_html,
               html_to_docx, plain_html_to_docx, write_docx)
from . import chat, claude
from .chat_ui import PAGE as CHAT_PAGE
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


# ---- the chat. Sessions and a typed API key live in memory only.

SESSIONS, KEY = {}, {"typed": None}
TEXT_FILES = (".txt", ".md", ".csv")


def api_key():
    return KEY["typed"] or os.environ.get("ANTHROPIC_API_KEY")


def chat_state():
    return {"key": "typed" if KEY["typed"] else "environment" if api_key() else None,
            "models": claude.MODELS, "efforts": claude.EFFORTS, "lanes": chat.LANES}


def chat_call(action, query, data):
    """Everything in the chat that answers at once; returns a dict."""
    if action == "state":
        return chat_state()
    if action == "key":
        key = json.loads(data)["key"].strip()
        if key and not re.fullmatch(r"[\x21-\x7e]{10,400}", key):
            raise ValueError("this does not look like an API key")
        KEY["typed"] = key or None
        return chat_state()
    if action == "new":
        while len(SESSIONS) >= 20:                  # the oldest goes first
            del SESSIONS[next(iter(SESSIONS))]
        name = secrets.token_urlsafe(16)
        SESSIONS[name] = chat.Session()
        return {"session": name}
    session = SESSIONS.get(query.get("session"))
    if session is None:
        raise ValueError("this chat is no longer open; reload the page to start a new one")
    if action == "stop":
        session.stop.set()
        return {}
    if not session.lock.acquire(blocking=False):
        raise ValueError("wait until the running request is finished")
    try:
        if action == "upload":
            name = os.path.basename(query.get("name") or "file")
            if name.lower().endswith(TEXT_FILES):
                session.add(name, text=data.decode("utf-8-sig", "replace"))
            else:
                session.add(name, parts=_load(data, name))
        elif action == "base":
            session.choose(json.loads(data)["file"])
        elif action == "remove":
            session.remove(json.loads(data)["file"])
        elif action == "undo":
            return {"undone": session.undo(), **session.describe()}
        else:
            raise ValueError("unknown action")
        return session.describe()
    finally:
        session.lock.release()


def chat_file(query):
    """(session, parts) of one version of one approach."""
    session = SESSIONS[query["session"]]
    return session, session.lanes[query["lane"]][int(query["version"])]


class Handler(BaseHTTPRequestHandler):
    def _ours(self):
        """Only pages served from here may use the chat: it holds documents and an API key."""
        port = self.server.server_address[1]
        hosts = {"127.0.0.1:%d" % port, "localhost:%d" % port}
        origin = self.headers.get("Origin")
        return self.headers.get("Host") in hosts and (
            origin is None or origin in {"http://" + h for h in hosts})

    def _chat_get(self, path, query):
        from urllib.parse import quote
        try:
            if path == "/api/chat/state":
                return self._send(200, json.dumps(chat_state()).encode("utf-8"), "application/json")
            session, parts = chat_file(query)
            if path == "/api/chat/preview":
                return self._send(200, chat.preview(parts).encode("utf-8"), "text/plain; charset=utf-8")
            if path == "/api/chat/file":
                stem = os.path.splitext(session.files[session.base]["name"])[0]
                name = "%s (%s, version %s).docx" % (stem, chat.LANES[query["lane"]], query["version"])
                return self._send(200, chat.to_bytes(parts), "application/vnd.openxmlformats-officedocument"
                                  ".wordprocessingml.document",
                                  [("Content-Disposition", "attachment; filename*=UTF-8''" + quote(name))])
        except (KeyError, IndexError, ValueError):
            pass
        self._send(404, b"not found", "text/plain")

    def _chat_send(self, query, data):
        """Run one request in the chosen approaches at the same time; a line of JSON per event."""
        session, order = SESSIONS.get(query.get("session")), json.loads(data)
        if session is None or session.base is None:
            raise ValueError("upload a Word document first")
        lanes = [lane for lane in chat.LANES if lane in order["lanes"]]
        if not lanes or not order["message"].strip():
            raise ValueError("write a request and choose at least one approach")
        if order["model"] not in [m["id"] for m in claude.MODELS] or order["effort"] not in claude.EFFORTS:
            raise ValueError("unknown model or effort")
        if not api_key():
            raise ValueError("enter an API key first")
        if not session.lock.acquire(blocking=False):
            raise ValueError("wait until the running request is finished")
        workers = []
        try:
            session.stop.clear()
            session.number += 1
            events = queue.Queue()

            def work(lane):
                try:
                    session.run(lane, order["message"].strip(), order["model"], order["effort"], api_key(),
                                lambda event: events.put({"lane": lane, **event}), order.get("fix", True))
                finally:
                    events.put(None)
            workers = [threading.Thread(target=work, args=(lane,), daemon=True) for lane in lanes]
            for worker in workers:
                worker.start()
            self.send_response(200)
            self.send_header("Content-Type", "application/x-ndjson; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            left = len(workers)
            while left:
                event = events.get()
                if event is None:
                    left -= 1
                    continue
                self.wfile.write(json.dumps(event).encode("utf-8") + b"\n")
                self.wfile.flush()
            self.wfile.write(json.dumps({"type": "done", "turn": session.number,
                                         **session.describe()}).encode("utf-8") + b"\n")
        except OSError:                             # the page was closed
            session.stop.set()
        finally:
            for worker in workers:
                worker.join()
            session.lock.release()

    def _send(self, status, body, content_type, headers=()):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        for key, value in headers:
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        from urllib.parse import parse_qsl, urlsplit
        url = urlsplit(self.path)
        if url.path.startswith("/api/chat/"):
            if not self._ours():
                return self._send(403, b"not allowed", "text/plain")
            return self._chat_get(url.path, dict(parse_qsl(url.query)))
        if url.path == "/chat":
            self._send(200, CHAT_PAGE.encode("utf-8"), "text/html; charset=utf-8")
        elif url.path == "/":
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
            if url.path.startswith("/api/chat/"):
                if not self._ours():
                    return self._send(403, b"not allowed", "text/plain")
                query, action = {k: v[0] for k, v in parse_qs(url.query).items()}, url.path[len("/api/chat/"):]
                if action == "send":
                    return self._chat_send(query, data)
                body = json.dumps(chat_call(action, query, data)).encode("utf-8")
                self._send(200, body, "application/json")
            elif url.path == "/api/to-html":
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
