import http.client
import io
import json
import re
import threading

import docx
import pytest

import mock_claude
from docx_html import WholeDocument, claude, docx_to_plain_html, plain_html_to_docx, read_docx, server
from docx_html.audit import audit, baseline
from docx_html.chat import IDS, SCHEMA, Replace, Session, to_bytes


@pytest.fixture(scope="module")
def contract(tmp_path_factory):
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "Sample Services Agreement"
    d.add_heading("Payment Terms", 1)
    p = d.add_paragraph("Payment is due in ")
    p.add_run("30 days").bold = True
    p.add_run(" of the invoice date.")
    t = d.add_table(3, 2, style="Table Grid")
    for cell, text in zip([c for r in t.rows for c in r.cells], ["Service", "Rate", "Design", "$100", "Support", "$80"]):
        cell.text = text
    d.add_paragraph("Either party may terminate with 30 days notice.")
    path = tmp_path_factory.mktemp("chat") / "contract.docx"
    d.save(path)
    return read_docx(str(path))


@pytest.fixture
def api(monkeypatch):
    mock = mock_claude.start()
    threading.Thread(target=mock.serve_forever, daemon=True).start()
    monkeypatch.setenv("ANTHROPIC_BASE_URL", "http://127.0.0.1:%d" % mock.server_address[1])
    monkeypatch.setattr(claude.time, "sleep", lambda s: None)
    yield mock
    mock.shutdown()
    mock.server_close()


def turn(session, lane, text="Change it", model="claude-opus-5-6", **more):
    events = []
    result = session.run(lane, text, model, "low", "sk-test-secret", events.append, **more)
    return result, events


def open_session(parts):
    session = Session()
    session.add("contract.docx", parts=parts)
    return session


def words(parts):
    d = docx.Document(io.BytesIO(to_bytes(parts)))
    return [p.text for p in d.paragraphs], [[c.text for c in r.cells] for r in d.tables[0].rows], \
        d.sections[0].header.paragraphs[0].text


# ---- the two approaches

def test_ids_lane_edits_corrects_and_measures(contract, api):
    session = open_session(contract)
    result, events = turn(session, "ids")
    assert result["ok"], result
    text, table, header = words(session.lanes["ids"][-1])
    assert "Payment is due in 45 days of the invoice date." in text
    assert table == [["Service", "Rate"], ["Design", "$120"], ["Support", "$90"], ["Travel", "$40"]]
    assert header == "Acme Services Agreement"
    assert len(result["rounds"]) == 2 and result["rejected"] == 0       # b999 was rejected, then corrected
    assert result["usage"] == {"input_tokens": 2000, "cache_creation_input_tokens": 400, "cache_read_input_tokens": 0,
                               "output_tokens": 1000, "thinking_tokens": 200}
    assert result["cost"] == pytest.approx((2000 * 4 + 400 * 5 + 1000 * 20) / 1e6)
    assert result["audit"]["score"] == 100 and result["document_tokens"] > 0
    assert set(result["times"]) == {"convert", "apply", "check", "total"}
    assert [x["text"] for x in result["audit"]["leftovers"]] == ["30 days"]     # in the last paragraph
    assert (result["audit"]["removed"], result["audit"]["added"]) == (0, 2)


def test_plain_lane_rebuilds_from_the_template(contract, api):
    session = open_session(contract)
    result, events = turn(session, "plain")
    assert result["ok"], result
    text, table, header = words(session.lanes["plain"][-1])
    assert "Either party may terminate with 45 days notice." in text and "A new closing paragraph." in text
    assert table[1] == ["Design", "$120"] and header == "Sample Services Agreement"
    assert result["audit"]["score"] == 100 and result["audit"]["added"] == 1
    assert len(session.lanes["ids"]) == 1               # the other approach was not touched


def test_a_new_paragraph_can_copy_another_one(contract, api, tmp_path):
    """The answer format must allow everything the instructions offer."""
    fields = SCHEMA["properties"]["edits"]["items"]["properties"]
    assert set(re.findall(r'"(\w+)":', IDS)) <= set(fields) | set(SCHEMA["properties"])
    looks = {}
    d = docx.Document(io.BytesIO(to_bytes(contract)))
    d.add_paragraph("An item", style="List Bullet")             # b5
    d.save(tmp_path / "list.docx")
    for like in (None, "b2"):
        session = open_session(read_docx(str(tmp_path / "list.docx")))
        api.reply = lambda body: json.dumps({"reply": "ok", "doc": re.search(r'data-doc="(\w+)"', body["messages"][0][
            "content"]).group(1), "edits": [{"action": "insert_after", "id": "b5", "html": "<p>New text</p>",
                                             "cells": None, "like": like}]})
        result, _ = turn(session, "ids")
        assert result["ok"] and result["rejected"] == 0, result
        d = docx.Document(io.BytesIO(to_bytes(session.lanes["ids"][-1])))
        looks[like] = next(p.style.name for p in d.paragraphs if p.text == "New text")
    assert looks == {None: "List Bullet", "b2": "Normal"}


def test_replace_lane_changes_pieces_and_corrects(contract, api):
    session = open_session(contract)
    result, events = turn(session, "replace")
    assert result["ok"], result
    parts = session.lanes["replace"][-1]
    text, table, header = words(parts)
    assert "Payment is due in 45 days of the invoice date." in text
    assert "Either party may terminate with 45 days notice." in text        # "all" reached both places
    assert table == [["Service", "Rate"], ["Design", "$120"], ["Support", "$90"]]
    assert header == "Sample Services Agreement"
    new = docx.Document(io.BytesIO(to_bytes(parts))).tables
    assert len(new) == 2 and new[1].style.name == "Table Grid"
    assert len(result["rounds"]) == 2 and result["rejected"] == 0            # $81 was rejected, then corrected
    assert result["audit"]["score"] == 100
    assert len(session.lanes["plain"]) == len(session.lanes["ids"]) == 1


@pytest.mark.parametrize("edit, error", [
    ({"find": "30 days", "replace": "45 days"}, "occurs 2 times"),
    ({"find": "31 days", "replace": "45 days"}, "does not occur"),
    ({"find": " ", "replace": "x"}, "is empty"),
    ({"find": "$100", "replace": "$120</p>"}, "same tags"),
    ({"find": "$100", "replace": "<b>$120"}, "same tags"),
    ({"find": "$100", "replace": "a < b"}, "same tags"),
    ({"find": "Heading1", "replace": "Heading2", "all": True}, "does not occur"),     # a class name is not text
    ({"find": "docx-html{", "replace": ""}, "does not occur"),                         # style sheets are out of reach
])
def test_unclear_replacements_are_rejected(contract, edit, error):
    work = Replace(contract)
    parts, steps, rejected = work.apply([{"all": False, **edit}])
    assert parts is contract and error in rejected[0]["error"] and not steps[0]["ok"]


def test_replacements_apply_to_the_document_as_shown(contract):
    work = Replace(contract)
    edits = [{"find": "Design", "replace": "Support", "all": False}, {"find": "Support", "replace": "Design", "all": False},
             {"find": ">Support<", "replace": ">X<", "all": False}]
    parts, steps, rejected = work.apply(edits)
    assert [row[0] for row in words(parts)[1]] == ["Service", "Support", "Design"]      # swapped, not merged
    assert len(rejected) == 1 and "overlaps" in rejected[0]["error"]
    parts, _steps, rejected = work.apply([{"find": ">Support<", "replace": ">Help<", "all": False}])
    assert not rejected and words(parts)[1][2][0] == "Help"
    paragraph = "<p" + work.shown.split("Either party")[0].rsplit("<p", 1)[1] + "Either party may terminate with 30 days notice.</span></p>"
    parts, steps, rejected = work.apply([{"find": paragraph, "replace": "", "all": False}])
    assert not rejected and not any("Either party" in t for t in words(parts)[0])


def test_requests_have_the_agreed_form(contract, api):
    session = open_session(contract)
    session.add("details.txt", text="Client: Acme Ltd")
    turn(session, "ids")
    turn(session, "plain", model="claude-haiku-5-5")
    sent = [r for r in api.requests if r[0] == "/v1/messages"]
    path, headers, body = sent[0]
    headers = {k.lower(): v for k, v in headers.items()}
    assert headers["x-api-key"] == "sk-test-secret" and headers["anthropic-version"] == "2026-10-21"
    assert headers["anthropic-beta"] == claude.FALLBACK_BETA and body["fallbacks"] == "default"
    assert body["stream"] is True and body["thinking"] == {"type": "adaptive"} and "temperature" not in body
    assert body["output_config"]["effort"] == "low" and body["output_config"]["format"]["type"] == "json_schema"
    assert "Client: Acme Ltd" in body["system"][1]["text"] and body["system"][1]["cache_control"]
    haiku = sent[-1]
    assert "fallbacks" not in haiku[2] and "format" not in haiku[2]["output_config"]


def test_pictures_are_not_sent_and_come_back(rich_docx, api):
    session = open_session(read_docx(str(rich_docx)))
    api.reply = lambda body: "<reply>ok</reply><document>%s</document>" % \
        body["messages"][0]["content"].split("<document_to_change>\n")[1].split("\n</document_to_change>")[0]
    result, events = turn(session, "plain")
    assert "base64" not in json.dumps(api.requests[-1][2]) and "picture-1" in json.dumps(api.requests[-1][2])
    pictures = next(i for i in result["audit"]["inventory"] if i["name"] == "Pictures")
    assert pictures["before"] == pictures["after"] > 0


def test_a_question_changes_nothing(contract, api):
    session = open_session(contract)
    api.reply = lambda body: json.dumps({"reply": "30 days.", "doc": "x", "edits": []}) \
        if "format" in body["output_config"] else "<reply>30 days.</reply>"
    for lane in ("plain", "replace", "ids"):
        result, _ = turn(session, lane)
        assert result["ok"] and not result["changed"] and result["reply"] == "30 days."
        assert len(session.lanes[lane]) == 1


@pytest.mark.parametrize("lane", ["plain", "replace", "ids"])
@pytest.mark.parametrize("what", ["max_tokens", "refusal", "cut", "garbage", "401"])
def test_a_bad_answer_never_changes_the_document(contract, api, lane, what):
    session = open_session(contract)
    if what in ("max_tokens", "refusal"):
        api.stop_reason = what
    elif what == "cut":
        api.cut = True
    elif what == "garbage":
        api.reply = lambda body: "<reply>x</reply><document><html><body>half"
    else:
        api.fail = [(401, "invalid x-api-key")]
    result, events = turn(session, lane)
    assert not result["ok"] and "not changed" in result["error"]
    assert len(session.lanes[lane]) == 1 and session.turns[lane] == []
    assert "sk-test-secret" not in json.dumps(events)


def test_busy_server_is_tried_again(contract, api):
    session = open_session(contract)
    api.fail = [(529, "Overloaded"), (429, "slow down")]
    result, events = turn(session, "plain")
    assert result["ok"] and sum("Trying again" in e.get("text", "") for e in events if e["type"] == "log") == 2


def test_history_and_undo(contract, api):
    session = open_session(contract)
    session.number = 1
    turn(session, "plain", "First request")
    session.number = 2
    api.reply = lambda body: "<reply>Only an answer</reply>"
    turn(session, "plain", "A question")
    assert "First request" in api.requests[-1][2]["messages"][0]["content"]
    assert session.undo() == 2 and len(session.lanes["plain"]) == 2
    assert session.undo() == 1 and len(session.lanes["plain"]) == 1 and session.undo() is None


def test_cost_counts_declined_attempts_and_long_haiku_prompts():
    usage = {"input_tokens": 1, "output_tokens": 1, "iterations": [
        {"type": "message", "model": "claude-opus-5-6", "input_tokens": 1000, "output_tokens": 0},
        {"type": "fallback_message", "model": "claude-opus-4-8", "input_tokens": 1000, "output_tokens": 100}]}
    assert claude.cost("claude-opus-4-8", usage) == pytest.approx((4000 + 5000 + 2500) / 1e6)
    assert claude.tokens(usage)["input_tokens"] == 2000
    assert claude.cost("claude-haiku-5-5", {"input_tokens": 100000}) == pytest.approx(0.01)
    assert claude.cost("claude-haiku-5-5", {"input_tokens": 100001}) == pytest.approx(0.0500005)
    assert claude.cost("unknown", {"input_tokens": 5}) is None


# ---- table rows, headers and footers in Edit by IDs

def test_row_edits_are_checked(contract):
    doc = WholeDocument(contract)
    results = doc.apply([{"action": "insert_row_after", "id": "b3.4", "cells": ["one"]},
                         {"action": "delete_row", "id": "b1"},
                         {"action": "insert_row_before", "id": "b3.3", "cells": ["A", "<b>B</b>"]},
                         {"action": "delete_row", "id": "b3.5"},
                         {"action": "delete", "id": "h1-b1"}])
    assert [r["ok"] for r in results] == [False, False, True, True, False]
    assert words(doc.save())[1] == [["Service", "Rate"], ["A", "B"], ["Design", "$100"]]


# ---- the check itself must notice what is lost

@pytest.mark.parametrize("change, label", [
    (lambda d: setattr(d.paragraphs[1].runs[1], "bold", False), "Bold"),
    (lambda d: setattr(d.paragraphs[1].runs[0].font, "name", "Arial"), "Font"),
    (lambda d: setattr(d.paragraphs[1].runs[0].font, "size", 254000), "Font size"),
    (lambda d: setattr(d.paragraphs[0], "style", d.styles["Heading 2"]), "Paragraph style"),
    (lambda d: setattr(d.paragraphs[1], "alignment", 1), "Alignment"),
    (lambda d: setattr(d.paragraphs[1].paragraph_format, "left_indent", 457200), "Indent"),
    (lambda d: setattr(d.tables[0], "style", d.styles["Normal Table"]), "Table style"),
    (lambda d: setattr(d.styles["Normal"].font, "size", 101600), "Font size"),
])
def test_audit_sees_a_lost_format(contract, tmp_path, change, label):
    d = docx.Document(io.BytesIO(to_bytes(contract)))
    change(d)
    d.save(tmp_path / "x.docx")
    found = audit(contract, read_docx(str(tmp_path / "x.docx")))
    assert label in dict(found["kinds"]) and found["score"] < 100
    assert audit(contract, contract)["lost"] == []


def test_audit_reports_leftovers_and_missing_things(contract, rich_docx):
    doc = WholeDocument(contract)
    doc.apply([{"action": "replace", "id": "b1", "html": "<h1>Rate $100 for March 1, 2026</h1>"}])
    before = doc.save()
    doc = WholeDocument(before)
    doc.apply([{"action": "replace", "id": "b1", "html": "<h1>Rate $120 for March 1, 2027</h1>"}])
    assert [x["text"] for x in audit(before, doc.save())["leftovers"]] == ["$100"]
    rich = read_docx(str(rich_docx))
    result = baseline(rich)
    lost = {i["name"] for i in result["plain"]["inventory"] if i["after"] < i["before"]}
    assert {"Comments", "Tracked changes"} <= lost
    assert not [i for i in result["ids"]["inventory"] if i["after"] < i["before"]]


# ---- the web page

@pytest.fixture
def web(api, monkeypatch):
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    monkeypatch.setitem(server.KEY, "typed", None)
    site = server.ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=site.serve_forever, daemon=True).start()
    port = site.server_address[1]

    def call(method, path, body=None, **headers):
        connection = http.client.HTTPConnection("127.0.0.1", port, timeout=30)
        connection.request(method, path, body, headers)
        response = connection.getresponse()
        return response.status, response.read()
    call.port = port
    yield call
    site.shutdown()
    site.server_close()


def test_chat_over_http(web, contract):
    assert b"Document chat" in web("GET", "/chat")[1]
    name = json.loads(web("POST", "/api/chat/new", "{}")[1])["session"]
    state = json.loads(web("POST", "/api/chat/upload?name=c.docx&session=" + name, to_bytes(contract))[1])
    assert state["base"] == 0 and state["files"][0]["baseline"]["ids"]["score"] == 100
    order = json.dumps({"message": "Change", "lanes": ["plain", "replace", "ids"], "model": "claude-opus-5-6", "effort": "low"})
    status, body = web("POST", "/api/chat/send?session=" + name, order)
    assert status == 400 and b"API key" in body
    status, body = web("POST", "/api/chat/key", json.dumps({"key": "sk-test-secret"}))
    assert status == 200 and b"sk-test" not in body
    status, body = web("POST", "/api/chat/send?session=" + name, order)
    events = [json.loads(line) for line in body.splitlines()]
    assert events[-1]["type"] == "done" and events[-1]["versions"] == {"plain": 1, "replace": 1, "ids": 1}
    assert {e["lane"] for e in events if e["type"] == "result" and e["ok"]} == {"plain", "replace", "ids"}
    assert b"sk-test-secret" not in body
    status, file = web("GET", "/api/chat/file?lane=ids&version=1&session=" + name)
    assert status == 200 and docx.Document(io.BytesIO(file)).tables[0].cell(1, 1).text == "$120"
    status, page = web("GET", "/api/chat/preview?lane=ids&version=1&session=" + name)
    assert status == 200 and b"Acme Services Agreement" in page


def test_other_websites_cannot_use_the_chat(web):
    assert web("POST", "/api/chat/new", "{}", Origin="https://example.com")[0] == 403
    assert web("POST", "/api/chat/new", "{}", Host="evil.test:%d" % web.port)[0] == 403
    assert web("GET", "/api/chat/state", Host="evil.test")[0] == 403
    assert web("POST", "/api/chat/new", "{}", Origin="http://127.0.0.1:%d" % web.port)[0] == 200
