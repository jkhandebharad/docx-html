"""A stand-in for the Claude API, so that the chat can be tried without a key.

    python tests/mock_claude.py 8799      then start the web page with
    ANTHROPIC_BASE_URL=http://127.0.0.1:8799

It is no model: it always makes the same change to out/contract-sample.docx
(30 days -> 45 days, $100 -> $120, header, one new row, one new paragraph).
"""
import json
import re
import sys
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

USAGE = {"input_tokens": 1000, "cache_creation_input_tokens": 200, "cache_read_input_tokens": 0}


def scripted(body):
    content = body["messages"][0]["content"]
    document = re.search(r"<document_to_change>\n(.*)\n</document_to_change>", content, re.S).group(1)
    if '"all"' in json.dumps(body["output_config"].get("format", {})):
        if "<rejected_edits>" in content:
            return json.dumps({"reply": "Corrected.", "edits": [{"find": "$80", "replace": "$90", "all": False}]})
        return json.dumps({"reply": "Changed the terms.", "edits": [
            {"find": "30 days", "replace": "45 days", "all": True},
            {"find": "$100", "replace": "$120", "all": False},
            {"find": "</table>", "replace": "</table>\n<table><tr><td><p>1 March</p></td><td><p>$500</p></td></tr></table>",
             "all": False},
            {"find": "$81", "replace": "$90", "all": False}]})
    if "format" not in body["output_config"]:
        document = re.sub(r'<style class="docx-styles">.*?</style>', "", document, flags=re.S)
        document = document.replace("30 days", "45 days").replace("$100", "$120")
        document = document.replace("</table>", "</table>\n<p>A new closing paragraph.</p>", 1)
        return "<reply>Changed the terms.</reply>\n<document>\n%s\n</document>" % document
    ids = {text: name for name, text in re.findall(r'<\w+ id="([\w.-]+)"[^>]*>(.*?)</(?:p|h\d)>', document)}
    if "<rejected_edits>" in content:
        edits = [{"action": "replace", "id": ids["$80"], "html": "<p>$90</p>", "cells": None}]
    else:
        def swap(name, html):
            return {"action": "replace", "id": name, "html": html, "cells": None}
        edits = [swap(ids["Payment is due in <b>30 days</b> of the invoice date."],
                      "<p>Payment is due in <b>45 days</b> of the invoice date.</p>"),
                 swap(ids["$100"], "<p>$120</p>"),
                 swap(ids["Sample Services Agreement"], "<p>Acme Services Agreement</p>"),
                 {"action": "insert_row_after", "id": ids["$80"], "html": None,
                  "cells": ["<p>Travel</p>", "<p>$40</p>"]},
                 swap("b999", "<p>wrong id</p>")]
    return json.dumps({"reply": "Changed the terms.", "edits": edits,
                       "doc": re.search(r'data-doc="(\w+)"', document).group(1)})


class Mock(BaseHTTPRequestHandler):
    def do_POST(self):
        server = self.server
        body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        server.requests.append((self.path, dict(self.headers), body))
        if self.path.endswith("count_tokens"):
            return self.answer(200, {"input_tokens": len(body["messages"][0]["content"]) // 3})
        if server.fail:
            status, message = server.fail.pop(0)
            return self.answer(status, {"type": "error", "error": {"type": "x", "message": message}})
        text = server.reply(body)
        self.send_response(200)
        self.send_header("request-id", "req_mock")
        self.end_headers()
        self.event({"type": "message_start", "message": {"model": body["model"], "usage": {**USAGE, "output_tokens": 1}}})
        self.event({"type": "content_block_start", "index": 0, "content_block": {"type": "thinking", "thinking": ""}})
        self.event({"type": "ping"})
        self.event({"type": "content_block_start", "index": 1, "content_block": {"type": "text", "text": ""}})
        for n in range(0, len(text), 400):
            time.sleep(server.delay)
            self.event({"type": "content_block_delta", "index": 1, "delta": {"type": "text_delta", "text": text[n:n + 400]}})
        if server.cut:
            return
        self.event({"type": "message_delta", "delta": {"stop_reason": server.stop_reason},
                    "usage": {"output_tokens": 500, "output_tokens_details": {"thinking_tokens": 100}}})
        self.event({"type": "message_stop"})

    def event(self, value):
        self.wfile.write(("event: %s\ndata: %s\n\n" % (value["type"], json.dumps(value))).encode())
        self.wfile.flush()

    def answer(self, status, value):
        data = json.dumps(value).encode()
        self.send_response(status)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):
        pass


def start(port=0, delay=0):
    server = ThreadingHTTPServer(("127.0.0.1", port), Mock)
    server.requests, server.fail, server.delay = [], [], delay
    server.reply, server.stop_reason, server.cut = scripted, "end_turn", False
    return server


if __name__ == "__main__":
    start(int(sys.argv[1]), 0.15).serve_forever()
