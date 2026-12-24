"""Editing the text inside text boxes by id."""
import io
import re

import docx
import pytest
from lxml import etree

from docx_html import Editor, WholeDocument, read_docx
from docx_html.audit import audit, baseline
from docx_html.chat import IDS, PLAIN, REPLACE, Ids, to_bytes

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:v="urn:schemas-microsoft-com:vml"')
TEXT = ('<w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>VERIFIED</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>COMPLAINT of JANE Q. SAMPLE</w:t></w:r></w:p></w:txbxContent>')
BOX = ('<w:r %s><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="900" cy="900"/>'
       '<wp:docPr id="7" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/'
       'wordprocessingShape"><wps:wsp><wps:spPr/><wps:txbx>%s</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>'
       '</wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:9pt"><v:textbox>%s</v:textbox></v:rect>'
       '</w:pict></mc:Fallback></mc:AlternateContent></w:r>') % (NS, TEXT, TEXT)
HOST = "b1.2"


@pytest.fixture
def parts(tmp_path):
    d = docx.Document()
    cells = d.add_table(1, 2).rows[0].cells
    cells[0].text = "JANE Q. SAMPLE, Plaintiff"
    cells[1].paragraphs[0].add_run("Date Filed:")
    cells[1].paragraphs[0]._p.append(etree.fromstring(BOX))
    d.add_paragraph("Body")
    d.sections[0].header.paragraphs[0]._p.append(etree.fromstring(BOX))
    d.save(tmp_path / "s.docx")
    return read_docx(str(tmp_path / "s.docx"))


def boxes(parts, name="word/document.xml"):
    """The paragraphs of every copy of every text box, as texts."""
    root = etree.fromstring(parts[name])
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    assert b"docxBoxed" not in parts[name] and b"docxKeep" not in parts[name]
    return [["".join(t.text or "" for t in p.iter(w + "t")) for p in b.iter(w + "p")] for b in root.iter(w + "txbxContent")]


def do(parts, *edits):
    doc = WholeDocument(parts)
    results = doc.apply(list(edits))
    docx.Document(io.BytesIO(to_bytes(doc.save())))
    return doc, results


def put(name, html, action="replace"):
    return {"action": action, "id": name, "html": html}


def test_the_text_is_shown_once_with_ids(parts):
    html = WholeDocument(parts).view()
    assert '<img id="b1.2.k1" alt="text box">' in html
    assert '<div data-box="b1.2.k1">\n<p id="b1.2.t1" style="text-align:center"><b>VERIFIED</b></p>\n<p id="b1.2.t2">' in html
    assert html.count("VERIFIED") == 2                      # body and header, without the second copies
    assert 'id="h1-b1.t1"' in html
    assert WholeDocument(parts).save() == parts


def test_replacing_changes_both_copies_and_keeps_the_look(parts):
    doc, [result] = do(parts, put("b1.2.t1", "<p><b>AMENDED</b></p>"))
    assert result["ok"], result
    after = doc.save()
    assert boxes(after) == [["AMENDED", "COMPLAINT of JANE Q. SAMPLE"]] * 2
    assert after["word/document.xml"].count(b'<w:jc w:val="center"/>') == 2
    assert not audit(parts, after)["lost"]


def test_header_boxes(parts):
    doc, [result] = do(parts, put("h1-b1.t1", "<p>AMENDED</p>"))
    name = next(n for n in parts if re.fullmatch(r"word/header\d*\.xml", n) and b"txbxContent" in parts[n])
    assert result["ok"] and boxes(doc.save(), name)[0][0] == boxes(doc.save(), name)[1][0] == "AMENDED"
    assert boxes(doc.save()) == boxes(parts)


def test_replace_all_reaches_boxes_cells_and_headers(parts):
    doc, [result] = do(parts, {"action": "replace_all", "find": "JANE Q. SAMPLE", "with": "MARIA LOPEZ"})
    assert result["ok"] and result["places"] == 3 and result["warnings"] == [], result
    assert boxes(doc.save()) == [["VERIFIED", "COMPLAINT of MARIA LOPEZ"]] * 2
    assert not any(b"JANE" in data for name, data in doc.save().items() if name.endswith(".xml"))


@pytest.mark.parametrize("first", [0, 1])
def test_the_paragraph_around_the_box_can_change_too(parts, first):
    edits = [put(HOST, '<p>Filed on: <img id="b1.2.k1"></p>'), put("b1.2.t2", "<p>PETITION</p>")]
    doc, results = do(parts, *(edits[::-1] if first else edits))
    assert all(r["ok"] for r in results), results
    assert boxes(doc.save()) == [["VERIFIED", "PETITION"]] * 2
    assert b"Filed on: " in doc.save()["word/document.xml"]
    assert "PETITION" in doc.view()


def test_replace_all_in_the_paragraph_and_its_box_at_once(parts):
    doc, results = do(parts, {"action": "replace_all", "find": "Date Filed", "with": "Filed"},
                      {"action": "replace_all", "find": "VERIFIED", "with": "AMENDED"}, put("b1.2.t2", "<p>PETITION</p>"))
    assert all(r["ok"] for r in results), results
    assert boxes(doc.save()) == [["AMENDED", "PETITION"]] * 2


def test_insert_and_delete_inside_a_box(parts):
    doc, results = do(parts, put("b1.2.t1", "<p>New line</p>", "insert_after"), {"action": "delete", "id": "b1.2.t2"},
                      {"action": "delete", "id": "b1.2.t1"})
    assert all(r["ok"] for r in results), results
    assert boxes(doc.save()) == [["New line"]] * 2
    name = results[0]["new_ids"][0]
    [last] = doc.apply([{"action": "delete", "id": name}])
    assert not last["ok"] and "text box" in last["error"]
    [again] = doc.apply([put(HOST, '<p>x<img id="b1.2.k1"></p>')])
    assert again["ok"] and doc.apply([put(name, "<p>Changed</p>")])[0]["ok"]
    assert boxes(doc.save()) == [["Changed"]] * 2


@pytest.mark.parametrize("edit", [put(HOST, "<p>without the box</p>"), {"action": "delete_row", "id": "b1.2.t1"},
                                  {"action": "insert_row_after", "id": "b1.2.t1", "cells": ["a", "b"]},
                                  put("b1.2.t9", "<p>x</p>")])
def test_rejected(parts, edit):
    doc, [result] = do(parts, edit)
    assert not result["ok"] and doc.save() == parts


def test_tracked_change_in_a_box(parts):
    doc, [result] = do(parts, put("b1.2.t1", "<p><del>VERIFIED</del><ins>AMENDED</ins></p>"))
    assert result["ok"] and doc.save()["word/document.xml"].count(b"<w:ins ") == 2
    assert not doc.apply([put("b1.2.t1", "<p>x</p>")])[0]["ok"]


def test_deleting_the_paragraph_forgets_its_box(parts):
    doc, results = do(parts, put(HOST, "<p>after</p>", "insert_after"), {"action": "delete", "id": HOST}, put("b1.2.t1", "<p>x</p>"))
    assert [r["ok"] for r in results] == [True, True, False] and boxes(doc.save()) == []


def test_find_names_the_paragraph_in_the_box(parts):
    assert [hit["id"] for hit in Editor(parts).find("complaint of")] == ["b1.2.t2"]


def test_every_block_can_be_written_back_without_loss(parts):
    report = baseline(parts)["ids"]
    assert report["notes"] == [] and not report["lost"]


def test_the_models_are_told_what_cannot_be_made(parts):
    for prompt in (IDS, PLAIN, REPLACE):
        assert all(word in prompt for word in ("footnotes", "table of contents", "page numbers", "landscape"))
    assert "data-box" in IDS and "data-box" in Ids(parts).shown
