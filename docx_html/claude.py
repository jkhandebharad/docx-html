"""A small client for the Claude API, with nothing but Python's own library.

    stream(request, key)          yields ("start"|"thinking"|"text"|"switch"|"end", value)
    count_tokens(model, text, key)
    cost(model, usage)            US dollars, or None for a model without a known price
"""
import http.client
import json
import os
import time
from urllib.parse import urlsplit

API_VERSION = "2026-10-21"
FALLBACK_BETA = "server-side-fallback-2026-07-01"
MAX_OUTPUT = 128000
TIMEOUT = 600               # seconds without a single byte; the API sends pings in between
EFFORTS = ("low", "medium", "high", "xhigh", "max")

MODELS = [
    {"id": "claude-opus-5-6", "name": "Claude Opus 5.6"},
    {"id": "claude-sonnet-5-6", "name": "Claude Sonnet 5.6"},
    {"id": "claude-haiku-5-5", "name": "Claude Haiku 5.5"},
]
NO_FALLBACK = {"claude-haiku-5-5"}
# US dollars per million tokens: input, cache write (5 minutes), cache read, output.
# From platform.claude.com/docs/en/about-claude/pricing, checked 2026-12-23.
PRICES = {
    "claude-opus-5-6": (4, 5, 0.20, 20), "claude-opus-5-5": (4, 5, 0.20, 20),
    "claude-opus-5": (5, 6.25, 0.50, 25), "claude-opus-4-8": (5, 6.25, 0.50, 25),
    "claude-sonnet-5-6": (2, 2.5, 0.10, 10), "claude-sonnet-5-5": (2, 2.5, 0.10, 10),
    "claude-sonnet-5": (2, 2.5, 0.20, 10), "claude-haiku-5-5": (0.10, 0.125, 0.01, 0.50),
}
HAIKU_LONG = (0.50, 0.625, 0.05, 2.50)      # the whole request, once its prompt is over 100,000 tokens
KINDS = ("input_tokens", "cache_creation_input_tokens", "cache_read_input_tokens", "output_tokens")


class ApiError(Exception):
    pass


def base_url():
    url = os.environ.get("ANTHROPIC_BASE_URL") or "https://api.anthropic.com"
    parts = urlsplit(url)
    if parts.scheme != "https" and parts.hostname not in ("127.0.0.1", "localhost", "::1"):
        raise ApiError("ANTHROPIC_BASE_URL must start with https://")
    return parts


def _open(path, payload, key, beta=None):
    parts = base_url()
    kind = http.client.HTTPSConnection if parts.scheme == "https" else http.client.HTTPConnection
    connection = kind(parts.hostname, parts.port, timeout=TIMEOUT)
    headers = {"content-type": "application/json", "anthropic-version": API_VERSION, "x-api-key": key}
    if beta:
        headers["anthropic-beta"] = beta
    try:
        connection.request("POST", parts.path.rstrip("/") + path, json.dumps(payload).encode("utf-8"), headers)
        return connection, connection.getresponse()
    except (OSError, http.client.HTTPException) as error:
        connection.close()
        raise ApiError("could not reach the Claude API: %s" % error)


def _problem(response):
    raw = response.read(20000)
    try:
        message = json.loads(raw)["error"]["message"]
    except (ValueError, KeyError, TypeError):
        message = raw.decode("utf-8", "replace")[:300] or response.reason
    hint = {401: "the API key was not accepted: ", 429: "rate limit reached: ",
            529: "the API is overloaded: "}.get(response.status, "")
    return "%sthe API answered %d: %s" % (hint, response.status, message)


def _request(path, payload, key, beta=None, tries=3, note=None):
    """Open a request; busy or failing servers are tried again before anything was read."""
    for n in range(tries):
        connection, response = _open(path, payload, key, beta)
        if response.status == 200:
            return connection, response
        message = _problem(response)
        after = response.getheader("retry-after")
        connection.close()
        if n + 1 == tries or not (response.status == 429 or response.status >= 500):
            raise ApiError(message)
        seconds = min(float(after), 30) if after and after.replace(".", "", 1).isdigit() else 2 ** (n + 1)
        if note:
            note("%s. Trying again in %g seconds." % (message, seconds))
        time.sleep(seconds)


def count_tokens(model, text, key):
    """Exact number of tokens of a text for this model (the API does not charge for this)."""
    connection, response = _request("/v1/messages/count_tokens", {
        "model": model, "messages": [{"role": "user", "content": text}]}, key)
    try:
        return json.loads(response.read())["input_tokens"]
    finally:
        connection.close()


def events(response):
    """The JSON values of a server-sent event stream."""
    data = []
    for raw in response:
        line = raw.decode("utf-8").rstrip("\r\n")
        if line.startswith("data:"):
            data.append(line[5:].lstrip(" "))
        elif not line and data:
            yield json.loads("\n".join(data))
            data = []


def build(model, system, content, effort="medium", schema=None):
    """(request body, beta header) for one answer."""
    request = {"model": model, "max_tokens": MAX_OUTPUT, "stream": True, "system": system,
               "thinking": {"type": "adaptive"}, "output_config": {"effort": effort},
               "messages": [{"role": "user", "content": content}]}
    if schema:
        request["output_config"]["format"] = {"type": "json_schema", "schema": schema}
    if model in NO_FALLBACK:
        return request, None
    request["fallbacks"] = "default"        # a declined request is answered by another model
    return request, FALLBACK_BETA


def stream(request, key, beta=None, note=None, stopped=lambda: False):
    connection, response = _request("/v1/messages", request, key, beta, note=note)
    usage, end = {}, {"stop_reason": None, "model": request["model"],
                      "request_id": response.getheader("request-id")}
    finished = False
    try:
        for event in events(response):
            if stopped():
                raise ApiError("stopped")
            kind = event.get("type")
            if kind == "message_start":
                usage.update(event["message"].get("usage") or {})
                end["model"] = event["message"].get("model") or end["model"]
                yield "start", end["model"]
            elif kind == "content_block_start":
                block = event["content_block"]
                if block["type"] == "thinking":
                    yield "thinking", None
                elif block["type"] == "fallback":
                    end["model"] = block["to"]["model"]
                    yield "switch", end["model"]
            elif kind == "content_block_delta" and event["delta"].get("type") == "text_delta":
                yield "text", event["delta"]["text"]
            elif kind == "message_delta":
                end["stop_reason"] = event["delta"].get("stop_reason") or end["stop_reason"]
                end["stop_details"] = event["delta"].get("stop_details")
                usage.update({k: v for k, v in (event.get("usage") or {}).items() if v is not None})
            elif kind == "message_stop":
                finished = True
            elif kind == "error":
                raise ApiError("the API stopped with an error: %s"
                               % (event.get("error") or {}).get("message", "unknown"))
    except (OSError, http.client.HTTPException, ValueError) as error:
        raise ApiError("the connection to the Claude API broke off: %s" % error)
    finally:
        connection.close()
    if not finished:
        raise ApiError("the connection to the Claude API broke off before the answer was complete")
    yield "end", {**end, "usage": tokens(usage), "cost": cost(end["model"], usage)}


def tokens(usage):
    """Every token that is billed, also of a model that declined before another one answered."""
    steps = usage.get("iterations") or [usage]
    out = {k: sum(step.get(k) or 0 for step in steps) for k in KINDS}
    out["thinking_tokens"] = (usage.get("output_tokens_details") or {}).get("thinking_tokens") or 0
    return out


def cost(model, usage):
    total = 0
    for step in usage.get("iterations") or [usage]:
        name = step.get("model") or model
        prices = PRICES.get(name)
        if prices is None:
            return None
        counts = [step.get(k) or 0 for k in KINDS]
        if name == "claude-haiku-5-5" and sum(counts[:3]) > 100000:
            prices = HAIKU_LONG
        total += sum(n * price for n, price in zip(counts, prices)) / 1e6
    return total
