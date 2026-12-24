"""Changing a text everywhere, and short names for repeated formatting."""
import io
import json
import re

import docx
import pytest
from docx.shared import Pt
from lxml import etree

from docx_html import Editor, WholeDocument, read_docx
from docx_html.audit import audit
from docx_html.chat import IDS, SCHEMA, Ids, to_bytes

N = 12


def build(tmp_path, change=None):
    """A summons: the date with a raised "th" and the names, in many paragraphs."""
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "Sample v. City, October 14th, 2021"
    cell = d.add_table(1, 2).rows[0].cells[0]
    cell.text = "JANE Q. SAMPLE, Plaintiff"
    for n in range(N):
        p = d.add_paragraph()
        p.paragraph_format.line_spacing = 2
        p.paragraph_format.first_line_indent = Pt(35.4)
        p.add_run("That on Octo")                    # Word splits words into runs
        p.add_run("ber 14")
        p.add_run("th").font.superscript = True
        p.add_run(", 2021, Defendant %d saw " % n)
        p.add_run("JANE Q. SAMPLE").bold = True
        p.add_run(".")
    d.add_paragraph("Jane Q. Sample owes $100, not $100.50 or $1,100 or $1000.")
    if change:
        change(d)
    d.save(tmp_path / "s.docx")
    return read_docx(str(tmp_path / "s.docx"))


@pytest.fixture
def parts(tmp_path):
    return build(tmp_path)


def everywhere(find, new):
    return {"action": "replace_all", "find": find, "with": new}


def opened(parts):
    return docx.Document(io.BytesIO(to_bytes(parts)))


def test_a_date_changes_everywhere_and_keeps_its_formatting(parts):
    doc = WholeDocument(parts)
    [result] = doc.apply([everywhere("October 14th, 2021", "March 3rd, 2024")])
    assert result["ok"] and result["places"] == N + 1 and result["warnings"] == [], result
    d = opened(doc.save())
    assert d.sections[0].header.paragraphs[0].text == "Sample v. City, March 3rd, 2024"
    for p in d.paragraphs[:N]:
        assert p.text.startswith("That on March 3rd, 2024, Defendant")
        assert [r.text for r in p.runs if r.font.superscript] == ["rd"]
        assert [r.text for r in p.runs if r.bold] == ["JANE Q. SAMPLE"]
    checked = audit(parts, doc.save())
    assert checked["score"] == 100 if "score" in checked else not checked["lost"]


def test_longer_name_and_tables_and_other_spellings(parts):
    doc = WholeDocument(parts)
    [result] = doc.apply([everywhere("JANE Q. SAMPLE", "MARIA LOPEZ")])
    assert result["places"] == N + 1 and "b1.1" in result["blocks"]
    assert result["warnings"] == ['"Jane Q. Sample" is still in b%d' % (N + 2)]
    d = opened(doc.save())
    assert d.tables[0].cell(0, 0).text == "MARIA LOPEZ, Plaintiff"
    assert [r.text for r in d.paragraphs[0].runs if r.bold] == ["MARIA LOPEZ"]


def test_only_whole_words_and_numbers(parts):
    editor = Editor(parts)
    [result] = editor.apply([everywhere("$100", "$120")])
    assert result["places"] == 1
    assert editor.text("b%d" % (N + 2)) == "Jane Q. Sample owes $120, not $100.50 or $1,100 or $1000."
    assert not editor.apply([everywhere("Octo", "x")])[0]["ok"]


def test_all_at_once_so_names_can_be_swapped(tmp_path):
    parts = build(tmp_path, lambda d: d.add_paragraph("Roe pays Doe. John Roe agrees."))
    editor = Editor(parts)
    results = editor.apply([everywhere("Roe", "Doe"), everywhere("Doe", "Roe"), everywhere("John Roe", "Ann Poe")])
    assert all(r["ok"] for r in results)
    assert editor.text("b%d" % (N + 3)) == "Doe pays Roe. Ann Poe agrees."


def test_other_edits_come_after_it(parts):
    editor = Editor(parts)
    last = "b%d" % (N + 2)
    results = editor.apply([{"action": "replace", "id": last, "html": "<p>Jane Q. Sample Smith</p>"},
                            everywhere("Jane Q. Sample", "Jane Q. Sample Smith")])
    assert all(r["ok"] for r in results) and [r["index"] for r in results] == [0, 1]
    assert editor.text(last) == "Jane Q. Sample Smith"


def test_curly_quotes_spaces_and_copied_tags(tmp_path):
    parts = build(tmp_path, lambda d: d.add_paragraph("Roe\u2019s\u00a0Shop & Co"))
    for find in ("Roe's Shop & Co", "<b>Roe\u2019s</b> Shop &amp; Co"):
        editor = Editor(parts)
        assert editor.apply([everywhere(find, "Roe's Store & Co")])[0]["ok"]
        assert editor.text("b%d" % (N + 3)) == "Roe\u2019s\u00a0Store & Co"


@pytest.mark.parametrize("edit", [everywhere("Nobody", "x"), everywhere("", "x"), everywhere(" ", "x"),
                                  everywhere("same", "same"), everywhere("JANE", "a\x01"), everywhere("JANE", "\ud800"),
                                  {"action": "replace_all", "find": "JANE"}, everywhere(3, None)])
def test_rejected_and_nothing_changes(parts, edit):
    doc = WholeDocument(parts)
    [result] = doc.apply([edit])
    assert not result["ok"] and result["error"]
    assert doc.save() == parts


def test_places_that_cannot_change_are_named(tmp_path):
    def change(d):
        p = d.add_paragraph("Sign: ")
        run = p.add_run("Zed Corp")
        ins = run._r.makeelement(docx.oxml.ns.qn("w:ins"), {docx.oxml.ns.qn("w:id"): "90"})
        run._r.addprevious(ins)
        ins.append(run._r)
        d.add_paragraph("Zed Corp and Yak Ltd")
    parts = build(tmp_path, change)
    [ok] = WholeDocument(parts).apply([everywhere("Zed Corp", "Acme")])
    assert ok["ok"] and ok["places"] == 1 and any("not changed in" in w for w in ok["warnings"]), ok


def test_comment_marks_and_bookmarks_survive(tmp_path):
    def change(d):
        p = d.add_paragraph("Pay ")
        d.add_comment(p.add_run("JANE Q. SAMPLE"), "check", "A")
    parts = build(tmp_path, change)
    doc = WholeDocument(parts)
    doc.apply([everywhere("JANE Q. SAMPLE", "MARIA LOPEZ")])
    xml = doc.save()["word/document.xml"].decode()
    for mark in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        assert xml.count(mark) == 1
    assert "MARIA LOPEZ" in re.search(r"commentRangeStart.*commentRangeEnd", xml, re.S).group(0)


def test_text_after_a_picture_or_field(tmp_path):
    def change(d):
        p = d.add_paragraph("Before ")
        for kind in ("begin", "end"):
            char = p.add_run()._r.makeelement(docx.oxml.ns.qn("w:fldChar"), {docx.oxml.ns.qn("w:fldCharType"): kind})
            p.add_run()._r.append(char)
        p.add_run(" and Zed Corp after")
    editor = Editor(build(tmp_path, change))
    [result] = editor.apply([everywhere("Zed Corp", "Acme")])
    assert result["ok"] and editor.text("b%d" % (N + 3)) == "Before [field: ] and Acme after"


# ---- short names

def test_repeated_formatting_is_written_once(parts):
    html = WholeDocument(parts).view()
    assert html.count("text-indent:35.4pt") == 1 and html.count('class="f1"') == N
    assert re.search(r"\.f1\{[^}]*line-height:2[^}]*\}", html)


def paragraph_xml(parts, n):
    return etree.tostring(opened(parts).paragraphs[n]._p.pPr)


@pytest.mark.parametrize("html", ['<p class="f1">New</p>', "<p>New</p>"])
def test_short_name_in_a_replacement_changes_no_formatting(parts, html):
    doc = WholeDocument(parts)                      # view() was called by another object
    [result] = doc.apply([{"action": "replace", "id": "b2", "html": html}])
    assert result["ok"], result
    assert opened(doc.save()).paragraphs[0].text == "New"
    assert paragraph_xml(doc.save(), 0) == paragraph_xml(parts, 0)
    assert b"f1" not in doc.save()["word/document.xml"]


def test_short_name_gives_a_new_paragraph_that_look(parts):
    doc = WholeDocument(parts)
    last = "b%d" % (N + 2)
    [result] = doc.apply([{"action": "insert_after", "id": last, "html": '<p class="f1">New</p>'}])
    assert result["ok"], result
    p = opened(doc.save()).paragraphs[-1]
    assert (p.text, p.paragraph_format.line_spacing, p.paragraph_format.first_line_indent.pt) == ("New", 2, 35.4)


def test_unknown_names_are_still_rejected(parts):
    assert not Editor(parts).apply([{"action": "replace", "id": "b2", "html": '<p class="f9">x</p>'}])[0]["ok"]


def test_a_style_with_such_a_name_is_not_mixed_up(tmp_path):
    parts = build(tmp_path, lambda d: d.add_paragraph("x", style=d.styles.add_style("f1", 1)))
    html = WholeDocument(parts).view()
    assert html.count('class="fx1"') == N and html.count('class="f1"') == 1


def test_the_chat_takes_it(parts):
    assert "replace_all" in SCHEMA["properties"]["edits"]["items"]["properties"]["action"]["enum"] and "replace_all" in IDS
    work = Ids(parts)
    empty = dict.fromkeys(("id", "html", "cells", "like"))
    _reply, answer = work.read(json.dumps({"reply": "ok", "doc": work.doc.version, "edits": [
        {**empty, **everywhere("October 14th, 2021", "March 3rd, 2024")}, {**empty, **everywhere("Nobody", "x")}]}))
    _parts, steps, rejected = work.apply(answer)
    assert steps[0]["text"].startswith("replace_all in %d places (b2, b3" % (N + 1)) and len(rejected) == 1
