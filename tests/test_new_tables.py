"""New tables and misplaced content in what a model writes must reach the Word file."""
import re

import docx
import pytest
from lxml import etree

import docx_html.chat as chat
from docx_html import WholeDocument, docx_to_plain_html, plain_html_to_docx, read_docx
from docx_html.xmljson import w

ROW = "<tr><td>1 March</td><td>$500</td></tr>"
STYLE = re.compile(rb'<w:style (?:(?!</w:style>).)*?w:styleId="TableGrid".*?</w:style>', re.S)


def make(tmp_path, table=None, grid_style=True, sections=1):
    d = docx.Document()
    d.add_heading("Terms", 1)
    d.add_paragraph("Payment is due.")
    if table is not None:
        t = d.add_table(1, 2, style=table or None)
        t.cell(0, 0).text, t.cell(0, 1).text = "Old", "Table"
        if not table:                                   # Word's own table without lines
            t._tbl.tblPr.remove(t._tbl.tblPr.find(w("tblStyle"))) if t._tbl.tblPr.find(w("tblStyle")) is not None else 0
    for n in range(1, sections):
        d.add_section()
        d.add_paragraph("Section %d" % (n + 1))
    d.save(tmp_path / "x.docx")
    parts = read_docx(str(tmp_path / "x.docx"))
    if not grid_style:
        parts["word/styles.xml"] = STYLE.sub(b"", parts["word/styles.xml"])
    return parts


def body(parts):
    xml = parts["word/document.xml"]
    assert b"docxNewTable" not in xml
    return etree.fromstring(xml).find(w("body"))


def look(table):
    pr = table.find(w("tblPr"))
    style, lines = pr.find(w("tblStyle")), pr.find(w("tblBorders"))
    return style.get(w("val")) if style is not None else "lines" if lines is not None else "none"


def order(parts):
    return ["|".join("".join(t.text or "" for t in x.iter(w("t"))) for x in ([el] if el.tag == w("p") else el.iter(w("tc"))))
            for el in body(parts) if el.tag in (w("p"), w("tbl"))]


def by_plain(parts, table):
    html = docx_to_plain_html(parts)[0]
    at = html.rfind("</div>")
    new, warnings = plain_html_to_docx(html[:at] + table + html[at:], parts)
    return body(new).findall(w("tbl"))[-1], new, warnings


def by_ids(parts, table):
    doc = WholeDocument(parts)
    result = doc.apply([{"action": "insert_after", "id": "b2", "html": table}])[0]
    assert result["ok"], result
    tables = body(doc.save()).findall(w("tbl"))
    return next(t for t in tables if "March" in "".join(t.itertext())), doc.save(), result["warnings"]


@pytest.mark.parametrize("add", [by_plain, by_ids])
@pytest.mark.parametrize("attributes", ["", ' class="TableGrid"', ' class="payment-table"'])
@pytest.mark.parametrize("document, expected", [
    ({"table": "Light Grid Accent 1"}, "LightGrid-Accent1"),
    ({}, "TableGrid"),
    ({"grid_style": False}, "lines"),
])
def test_a_new_table_can_be_seen(tmp_path, add, attributes, document, expected):
    table, _parts, _warnings = add(make(tmp_path, **document), "<table%s>%s</table>" % (attributes, ROW))
    if "TableGrid" in attributes and document.get("grid_style", True):
        expected = "TableGrid"                          # the style that was asked for exists
    assert look(table) == expected


@pytest.mark.parametrize("add", [by_plain, by_ids])
def test_a_table_asked_to_have_no_lines_gets_none(tmp_path, add):
    table, _parts, _warnings = add(make(tmp_path), '<table style="border:none">%s</table>' % ROW)
    assert look(table) != "TableGrid"
    table, _parts, _warnings = add(make(tmp_path), '<table border="0">%s</table>' % ROW)
    assert look(table) == "none"


def test_an_old_table_without_lines_stays_that_way(tmp_path):
    parts = make(tmp_path, table="")
    html = docx_to_plain_html(parts)[0]
    assert look(body(plain_html_to_docx(html, parts)[0]).find(w("tbl"))) == "none"
    bare = re.sub(r"<table[^>]*>", "<table>", html)     # even if the model drops its attributes
    assert look(body(plain_html_to_docx(bare, parts)[0]).find(w("tbl"))) == "none"


def test_tables_that_touch_are_not_joined(tmp_path):
    parts = make(tmp_path, table="Table Grid")
    _table, new, _warnings = by_plain(parts, "<table>%s</table><table>%s</table>" % (ROW, ROW))
    tags = [el.tag for el in body(new)]
    assert tags.count(w("tbl")) == 3
    assert not any(a == b == w("tbl") for a, b in zip(tags, tags[1:]))


def test_content_outside_the_sections_is_kept_in_order(tmp_path):
    parts = make(tmp_path, sections=2)
    html = docx_to_plain_html(parts)[0]
    html = html.replace('<div id="section-1"', "<p>Very first</p><div id=\"section-1\"", 1)
    html = html.replace('<div id="section-2"', "<table>%s</table>loose words<div id=\"section-2\"" % ROW, 1)
    html = html.replace("</main>", "<p>Late</p></main><p>Last</p>")
    new, warnings = plain_html_to_docx(html, parts)
    assert [t for t in order(new) if t] == ["Very first", "Terms", "Payment is due.", "1 March|$500", "loose words",
                                            "Section 2", "Late", "Last"]
    assert not [x for x in warnings if x.startswith("text check")]
    assert len(list(body(new).iter(w("sectPr")))) == 2


def test_missing_text_is_reported_on_the_card(tmp_path, monkeypatch):
    parts = make(tmp_path)
    real = chat.plain_html_to_docx
    monkeypatch.setattr(chat, "plain_html_to_docx", lambda html, p: (real(html.replace("Payment is due.", ""), p)[0],
                        ["text check: 1 block(s) of text in the HTML are not in the Word document; first: \"Payment\""]))
    info = {"stop_reason": "end_turn", "usage": {k: 0 for k in chat.claude.KINDS}, "cost": 0}
    monkeypatch.setattr(chat.claude, "count_tokens", lambda *a: 1)
    monkeypatch.setattr(chat.claude, "stream", lambda *a, **k: iter([
        ("text", "<reply>ok</reply><document>%s</document>" % docx_to_plain_html(parts)[0]), ("end", dict(info))]))
    session = chat.Session()
    session.add("x.docx", parts=parts)
    result = session.run("plain", "x", "claude-opus-5-6", "low", "key", lambda event: None)
    assert result["ok"] and len(result["missing"]) == 1 and "1 block" in result["missing"][0]
