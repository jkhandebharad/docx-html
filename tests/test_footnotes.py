"""Editing footnotes and endnotes, and adding real footnotes."""
import io
import re

import docx
import pytest
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree

from docx_html import WholeDocument, check_document, read_docx
from docx_html.audit import baseline
from docx_html.chat import IDS, PLAIN, to_bytes

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
w = "{%s}" % W


def note(kind, n, text):
    return ('<w:%s w:id="%d"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rStyle '
            'w:val="FootnoteReference"/></w:rPr><w:%sRef/></w:r><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:tab/>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p></w:%s>' % (kind, n, kind, text, kind))


def notes_xml(kind, *notes):
    return ('<w:%ss xmlns:w="%s"><w:%s w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:%s>%s</w:%ss>'
            % (kind, W, kind, kind, "".join(notes), kind)).encode()


@pytest.fixture
def bare(tmp_path):
    d = docx.Document()
    d.add_paragraph("Notice was served on time.")
    d.add_table(1, 1).rows[0].cells[0].text = "In a cell"
    d.sections[0].header.paragraphs[0].text = "JANE SAMPLE v. City"
    d.save(tmp_path / "bare.docx")
    return read_docx(str(tmp_path / "bare.docx"))


@pytest.fixture
def parts(tmp_path):
    d = docx.Document()
    for name, kind in (("footnote text", 1), ("footnote reference", 2)):
        style = d.styles.add_style(name, kind)
        style.element.set(w + "styleId", {1: "FootnoteText", 2: "FootnoteReference"}[kind])
    for text, tag, n in (("First JANE SAMPLE", "footnote", 5), ("Second", "footnote", 2), ("Third", "endnote", 1)):
        run = d.add_paragraph(text).add_run()
        run._r.append(etree.fromstring('<w:rPr xmlns:w="%s"><w:rStyle w:val="FootnoteReference"/></w:rPr>' % W))
        run._r.append(etree.fromstring('<w:%sReference xmlns:w="%s" w:id="%d"/>' % (tag, W, n)))
    d.sections[0].header.paragraphs[0].text = "JANE SAMPLE v. City"
    for kind, rel, notes in (("footnote", RT.FOOTNOTES, [(2, "See Doe v. Roe."), (5, "JANE SAMPLE testified.")]),
                             ("endnote", RT.ENDNOTES, [(1, "End of JANE SAMPLE.")])):
        d.part.relate_to(Part(PackURI("/word/%ss.xml" % kind), "application/vnd.openxmlformats-officedocument."
                              "wordprocessingml.%ss+xml" % kind, notes_xml(kind, *[note(kind, *n) for n in notes]), d.part.package), rel)
    d.save(tmp_path / "notes.docx")
    return read_docx(str(tmp_path / "notes.docx"))


def do(parts, *edits):
    doc = WholeDocument(parts)
    results = doc.apply(list(edits))
    after = doc.save()
    docx.Document(io.BytesIO(to_bytes(after)))
    assert all(b"docxKeep" not in d and b"new-note" not in d for n, d in after.items() if n.endswith(".xml"))
    return doc, after, results


def put(name, html, action="replace"):
    return {"action": action, "id": name, "html": html}


def texts(parts, kind="footnote"):
    """{number: text} of the notes, without the separators."""
    root = etree.fromstring(parts["word/%ss.xml" % kind])
    return {n.get(w + "id"): "".join(t.text or "" for t in n.iter(w + "t")) for n in root if n.get(w + "type") is None}


def marks(parts):
    return [m.get(w + "id") for m in etree.fromstring(parts["word/document.xml"]).iter(w + "footnoteReference")]


# ---- existing notes

def test_notes_are_shown_in_the_order_of_their_marks(parts):
    html = WholeDocument(parts).view()
    assert re.findall(r'alt="((?:foot|end)note \d)"', html) == ["footnote 1", "footnote 2", "endnote 1"]
    shown = re.findall(r'<div data-note="([^"]+)">\n<p id="([^"]+)"[^>]*>(.*?)</p>', html)
    assert [(a, b) for a, b, _t in shown] == [("footnote 1", "f-b2"), ("footnote 2", "f-b1"), ("endnote 1", "e-b1")]
    assert shown[0][2].endswith("JANE SAMPLE testified.") and 'alt="note number"' in shown[0][2]
    assert WholeDocument(parts).save() == parts


def test_the_text_of_a_note_can_be_changed(parts):
    _doc, after, results = do(parts, put("f-b1", '<p><img id="f-b1.k1">\tSee <i>Poe v. Roe</i>.</p>'),
                              put("e-b1", '<p><img id="e-b1.k1">\tNew end.</p>'))
    assert all(r["ok"] for r in results), results
    assert texts(after) == {"2": "See Poe v. Roe.", "5": "JANE SAMPLE testified."} and texts(after, "endnote") == {"1": "New end."}
    assert after["word/document.xml"] == parts["word/document.xml"]
    assert after["word/footnotes.xml"].count(b'<w:sz w:val="18"/>') >= 2 and b"<w:i/>" in after["word/footnotes.xml"]


def test_replace_everywhere_reaches_notes(parts):
    _doc, after, [result] = do(parts, {"action": "replace_all", "find": "JANE SAMPLE", "with": "MARY MAJOR"})
    assert result["ok"] and result["places"] == 4 and not result["warnings"], result
    assert not any(b"JANE" in data for name, data in after.items() if name.endswith(".xml"))


@pytest.mark.parametrize("edit", [put("f-b1", "<p>without its number</p>"), {"action": "delete", "id": "f-b1"},
                                  put("b1", "<p>without the mark</p>"), put("f-b1", '<p><img id="f-b1.k1">x<footnote>y</footnote></p>'),
                                  put("h1-b1", "<p>x<footnote>y</footnote></p>")])
def test_rejected(parts, edit):
    _doc, after, [result] = do(parts, edit)
    assert not result["ok"] and after == parts


def test_header_and_note_edits_survive_later_edits(parts):
    doc = WholeDocument(parts)
    for edit in (put("h1-b1", "<p>Header</p>"), put("f-b1", '<p><img id="f-b1.k1">\tNote</p>'), put("b2", '<p>Two<img id="b2.k1"></p>'),
                 put("b1", '<p>One<img id="b1.k1"><footnote>New</footnote></p>')):
        assert doc.apply([edit])[0]["ok"]
    after = doc.save()
    assert docx.Document(io.BytesIO(to_bytes(after))).sections[0].header.paragraphs[0].text == "Header"
    assert texts(after) == {"2": "Note", "5": "JANE SAMPLE testified.", "6": "New"}


def test_writing_everything_back_loses_nothing(parts):
    report = baseline(parts)["ids"]
    assert report["notes"] == [] and report["lost_count"] == 0


# ---- new footnotes

def test_a_new_footnote_looks_like_the_others(parts):
    doc, after, [result] = do(parts, put("b2", '<p>Second<img id="b2.k1"> and more<footnote>See <i>CPLR</i> 3020 &amp; 3021.</footnote>, too.</p>'))
    assert result["ok"], result
    assert texts(after)["6"] == "See CPLR 3020 & 3021." and marks(after) == ["5", "2", "6"]
    new = etree.fromstring(after["word/footnotes.xml"])[-1]
    p = new[0]
    assert [c.tag for c in new] == [w + "p"] and p.find(w + "pPr/" + w + "pStyle").get(w + "val") == "FootnoteText"
    assert len(list(p.iter(w + "footnoteRef"))) == len(list(p.iter(w + "tab"))) == 1
    assert all(r.find(w + "rPr/" + w + "sz").get(w + "val") == "18" for r in p.iter(w + "r") if r.find(w + "t") is not None)
    mark = [m for m in etree.fromstring(after["word/document.xml"]).iter(w + "footnoteReference")][-1].getparent()
    assert mark.find(w + "rPr/" + w + "rStyle").get(w + "val") == "FootnoteReference"
    assert "".join(t.text for t in mark.getnext().iter(w + "t")) == ", too."
    assert '<div data-note="footnote 3">' in doc.view()
    [again] = doc.apply([put("f-b3", '<p><img id="f-b3.k1">\tChanged.</p>')])
    assert again["ok"] and texts(doc.save())["6"] == "Changed."


def test_first_footnote_of_a_document(bare):
    _doc, after, results = do(bare, put("b1", "<p>Notice was served<footnote>See GML 50-e.</footnote> on time.<footnote><p>Two</p></footnote></p>"),
                              put("b1", "<p>New paragraph<footnote>Three</footnote></p>", "insert_after"),
                              put("b2.1", "<p>In a cell<footnote>Four</footnote></p>"))
    assert all(r["ok"] for r in results), results
    assert texts(after) == {"1": " See GML 50-e.", "2": " Two", "3": " Three", "4": " Four"} and marks(after) == ["1", "2", "3", "4"]
    assert after["[Content_Types].xml"].count(b"footnotes+xml") == 1
    assert after["word/_rels/document.xml.rels"].count(b"/footnotes\"") == 1
    assert after["word/document.xml"].count(b'<w:vertAlign w:val="superscript"/>') == 4
    assert check_document(after) == [] or all("footnote" in p for p in check_document(after))


def test_a_new_row_can_hold_a_footnote(bare):
    _doc, after, [result] = do(bare, {"action": "insert_row_after", "id": "b2.1", "cells": ["<p>Row<footnote>Note</footnote></p>"]})
    assert result["ok"] and texts(after) == {"1": " Note"}


def test_new_footnotes_are_not_searched_by_the_same_answer(parts):
    _doc, after, results = do(parts, {"action": "replace_all", "find": "JANE SAMPLE", "with": "JANE SAMPLE JR."},
                              put("b2", '<p>Second<img id="b2.k1"><footnote>JANE SAMPLE JR. agrees.</footnote></p>'))
    assert all(r["ok"] for r in results) and texts(after)["6"] == "JANE SAMPLE JR. agrees."


@pytest.mark.parametrize("html", ["<p>x<footnote> </footnote></p>", "<p>x<footnote><p>a</p><p>b</p></footnote></p>", "<p>x<endnote>y</endnote></p>",
                                  '<p><a href="https://example.com">x<footnote>y</footnote></a></p>', "<p>x<footnote>a<footnote>b</footnote></footnote></p>",
                                  '<p class="Nope">x<footnote>y</footnote></p>', '<p>x<footnote>y</footnote><img id="b9.k1"></p>'])
def test_wrong_footnotes_change_nothing(bare, html):
    _doc, after, results = do(bare, put("b1", html), put("b1", html, "insert_after"))
    assert not any(r["ok"] for r in results), results
    assert after == bare


def test_a_link_in_a_footnote(bare):
    _doc, after, [result] = do(bare, put("b1", '<p>x<footnote>See <a href="https://example.com/a">this</a>.</footnote></p>'))
    assert result["ok"] and b"https://example.com/a" in after["word/_rels/footnotes.xml.rels"]
    assert b"example.com" not in after["word/_rels/document.xml.rels"]


def test_a_footnote_in_a_tracked_insertion(bare):
    _doc, after, [result] = do(bare, put("b1", "<p>Notice was served on time<ins>, twice<footnote>See B.</footnote></ins>.</p>"))
    assert result["ok"], result
    mark = next(etree.fromstring(after["word/document.xml"]).iter(w + "footnoteReference"))
    assert any(a.tag == w + "ins" for a in mark.iterancestors())


def test_the_prompts():
    assert "<footnote>" in IDS and "footnotes, endnotes" not in IDS and "footnotes, endnotes" in PLAIN
