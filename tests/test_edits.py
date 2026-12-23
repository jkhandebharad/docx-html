import base64
import io
import json
import re

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from lxml import etree

from docx_html import (EditError, Editor, docx_to_plain_html, plain_html_to_docx, read_docx,
                       write_docx)
from docx_html.__main__ import main
from docx_html.edits import read_items, readable
from docx_html.server import edit_by_ids, view_by_ids
from docx_html.xmljson import w

FLD = '<w:r><w:fldChar w:fldCharType="%s"/></w:r>'
CLAUSE = (
    '<w:p %s w:rsidR="00AA11BB"><w:pPr><w:spacing w:before="60" w:after="120"/><w:jc w:val="both"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="MS Mincho"/><w:kern w:val="2"/>'
    '<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">Payment is due in </w:t></w:r>'
    '<w:bookmarkStart w:id="70" w:name="_Ref1"/>'
    '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/><w:sz w:val="22"/></w:rPr><w:t>30 days</w:t></w:r>'
    '<w:bookmarkEnd w:id="70"/>'
    '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr>'
    '<w:t xml:space="preserve"> of invoice</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r>'
    '<w:r><w:t>.</w:t></w:r></w:p>')
REF = ('<w:p %s><w:r><w:t xml:space="preserve">See </w:t></w:r>' + FLD % "begin"
       + '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r>'
       + FLD % "separate" + '<w:r><w:t>30 days</w:t></w:r>' + FLD % "end"
       + '<w:r><w:t xml:space="preserve"> above.</w:t></w:r></w:p>')
TOC = ['<w:p %s>' + FLD % "begin" + '<w:r><w:instrText> TOC </w:instrText></w:r>' + FLD % "separate"
       + '<w:r><w:t>Entry one</w:t></w:r></w:p>', '<w:p %s><w:r><w:t>Entry two</w:t></w:r></w:p>',
       '<w:p %s>' + FLD % "end" + '</w:p>']


def build(*pieces):
    d = Document()
    for piece in pieces:
        if piece.startswith("<"):
            d.element.body.insert(len(d.element.body) - 1, parse_xml(piece % nsdecls("w")))
        else:
            style, _sep, text = piece.partition("|")
            d.add_paragraph(text, style=style or None)
    b = io.BytesIO()
    d.save(b)
    return read_docx(b)


def reopened(editor):
    b = io.BytesIO()
    write_docx(editor.save(), b)
    return Document(b)


def one(editor, action, name, html=None, **more):
    return editor.apply([{"action": action, "id": name, "html": html, **more}])[0]


def body_xml(editor):
    return [etree.tostring(el) for el in editor.body]


def shown(editor, name):
    """The inside of one block as the view shows it."""
    return re.search(r'<(\w+) id="%s"[^>]*>(.*?)</\1>' % re.escape(name), editor.view(), re.S).group(2)


def test_view_is_small_and_has_ids(rich_docx):
    editor = Editor(read_docx(rich_docx))
    html = editor.view()
    assert '<h1 id="b2" class="Heading1">Heading one</h1>' in html
    assert "<b>bold</b>" in html and "<script" not in html and "base64" not in html
    assert re.search(r'<td colspan="2"><p id="b\d+\.4">Merged', html)
    assert ".Heading1{" in html and ".Heading9{" not in html
    assert html.count('data-num="\u2022"') == 1 and html.count('data-num="1."') == 1
    assert len(html) < len(docx_to_plain_html(read_docx(rich_docx))[0]) / 2


def test_nothing_changes_without_edits(rich_docx):
    parts = read_docx(rich_docx)
    editor = Editor(parts)
    editor.view(), editor.outline(), editor.find("bold")
    assert editor.save() == parts


def test_replace_changes_only_that_block(rich_docx):
    parts = read_docx(rich_docx)
    editor = Editor(parts)
    before = body_xml(editor)
    result = one(editor, "replace", "b2", '<h1 id="b2" class="Heading1">New heading</h1>')
    assert result["ok"] and (result["before"], result["after"]) == ("Heading one", "New heading")
    after = body_xml(editor)
    assert [n for n, (a, b) in enumerate(zip(before, after)) if a != b] == [1]
    saved = editor.save()
    assert [n for n in parts if parts[n] != saved[n]] == ["word/document.xml"]
    assert list(saved) == list(parts)
    assert reopened(editor).paragraphs[1].style.name == "Heading 1"


@pytest.mark.parametrize("which", ["rich", "legal"])
def test_returning_blocks_unchanged_changes_nothing_visible(rich_docx, which):
    parts = read_docx(rich_docx) if which == "rich" else build(CLAUSE, REF, "List Number|item")
    editor = Editor(parts)
    html = editor.view()
    texts = {n: editor.text(n) for n in editor.blocks}
    edits = [{"action": "replace", "id": m.group(2), "html": m.group(0)} for m in
             re.finditer(r'<(p|h\d) id="([\w.]+)"[^>]*>.*?</\1>', html, re.S)
             if "data-locked" not in m.group(0)]
    results = editor.apply(edits)
    assert len(edits) > 2 and [r for r in results if not r["ok"] or r["warnings"]] == []
    assert editor.view() == html
    assert {n: editor.text(n) for n in editor.blocks} == texts


def test_replacement_keeps_formatting_footnote_and_bookmark():
    editor = Editor(build(CLAUSE, REF))
    result = one(editor, "replace", "b1",
                 'Payment is due in <b>45 days</b> of invoice<img id="b1.k1">, <i>at the latest</i>.')
    assert result["ok"], result
    p = editor.blocks["b1"]
    assert result["after"] == "Payment is due in 45 days of invoice[footnote], at the latest."
    assert p.get(w("rsidR")) == "00AA11BB"
    assert p.find("%s/%s" % (w("pPr"), w("jc"))).get(w("val")) == "both"
    assert len(p.findall(".//" + w("footnoteReference"))) == 1
    kids = [etree.QName(c).localname for c in p]
    start, end = kids.index("bookmarkStart"), kids.index("bookmarkEnd")
    assert "".join(t.text for c in p[start:end] for t in c.iter(w("t"))) == "45 days"
    first = p.find(w("r"))
    assert first.find(".//" + w("kern")) is not None        # hidden properties survive
    assert first.find(".//" + w("rFonts")).get(w("eastAsia")) == "MS Mincho"
    late = next(r for r in p.iter(w("r")) if "latest" in "".join(t.text for t in r.iter(w("t"))))
    assert late.find(".//" + w("i")) is not None


def test_text_without_the_paragraphs_font_stays_without_it():
    editor = Editor(build(CLAUSE))
    assert '<span style="font-size:inherit;font-family:inherit">.</span>' in editor.view()
    p = editor.blocks["b1"]
    before = [etree.tostring(r) for r in p.iter(w("r"))]
    assert one(editor, "replace", "b1", '<p id="b1">%s</p>' % shown(editor, "b1"))["ok"]
    assert [etree.tostring(r) for r in p.iter(w("r"))] == before


def test_paragraph_and_style_changes():
    editor = Editor(build(CLAUSE, "|plain"))
    keep = '<img id="b1.k1">'
    assert one(editor, "replace", "b1", '<p style="text-align:center;font-size:14pt">x%s</p>' % keep)["ok"]
    p = editor.blocks["b1"]
    assert p.find(".//" + w("jc")).get(w("val")) == "center"
    assert p.find(".//" + w("spacing")).get(w("after")) == "120"
    assert p.find("%s/%s/%s" % (w("r"), w("rPr"), w("sz"))).get(w("val")) == "28"
    assert one(editor, "replace", "b2", "<h2>Now a heading</h2>")["ok"]
    assert reopened(editor).paragraphs[1].style.name == "Heading 2"


@pytest.mark.parametrize("edit, reason", [
    ({"action": "replace", "id": "b99", "html": "x"}, "no block"),
    ({"action": "replace", "id": "b1", "html": "<p>no footnote</p>"}, "must keep"),
    ({"action": "replace", "id": "b1", "html": '<img id="b1.k1"><img id="b1.k1">'}, "more than once"),
    ({"action": "replace", "id": "b2", "html": '<img id="b1.k1">'}, "does not belong"),
    ({"action": "replace", "id": "b2", "html": "<p>a</p><p>b</p>"}, "exactly one"),
    ({"action": "replace", "id": "b2", "html": "<table><tr><td>a</td></tr></table>"}, "only be replaced"),
    ({"action": "replace", "id": "b2", "html": '<p class="Nope">a</p>'}, "no style"),
    ({"action": "replace", "id": "b2"}, "needs html"),
    ({"action": "rename", "id": "b2", "html": ""}, "unknown action"),
    ({"action": "insert_after", "id": "b2", "html": " "}, "nothing to insert"),
    ({"action": "replace", "id": "b3", "html": "x"}, "tracked changes"),
    ({"action": "replace", "id": "b5", "html": "x"}, "part of a field"),
    ({"action": "delete", "id": "b5"}, "part of a field"),
    ({"action": "insert_after", "id": "b4", "html": "x"}, "part of a field"),
    ("not an object", "must be an object"),
])
def test_bad_edits_are_rejected_and_change_nothing(edit, reason):
    tracked = ('<w:p %s><w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>new</w:t>'
               '</w:r></w:ins></w:p>')
    editor = Editor(build(CLAUSE, REF, tracked, *TOC))
    before = body_xml(editor)
    result = editor.apply([edit])[0]
    assert not result["ok"] and reason in result["error"], result
    assert body_xml(editor) == before and not editor.changed


def test_inserts_keep_order_and_copy_formatting():
    editor = Editor(build("Heading 1|Terms", CLAUSE, "|last"))
    results = editor.apply([
        {"action": "insert_after", "id": "b2", "html": "<p>First new</p>"},
        {"action": "insert_after", "id": "b2", "html": "<p>Second <b>new</b></p>"},
        {"action": "insert_after", "id": "b1", "html": "<p>Under the heading</p>"},
        {"action": "insert_before", "id": "b1", "html": "<h1>Before</h1>"}])
    assert all(r["ok"] for r in results), results
    doc = reopened(editor)
    texts = [p.text for p in doc.paragraphs]
    assert texts[0:3] == ["Before", "Terms", "Under the heading"]
    assert texts[4:] == ["First new", "Second new", "last"]
    for n in (2, 4, 5):
        p = doc.paragraphs[n]
        assert p.alignment == 3 and p.runs[0].font.name == "Georgia" and not p.runs[0].bold
    assert doc.paragraphs[5].runs[1].bold
    assert results[0]["new_ids"] == ["b4"] and one(editor, "replace", "b4", "again")["ok"]


def test_numbers_follow_the_list():
    editor = Editor(build("List Number|one", "List Number|two", "List Number|three"))
    assert one(editor, "insert_after", "b1", "<ol><li>between</li></ol>")["ok"]
    assert one(editor, "insert_after", "b3", "<p>end</p>")["ok"]
    assert re.findall(r'data-num="([^"]+)"[^>]*>(\w+)', editor.view()) == [
        ("1.", "one"), ("2.", "between"), ("3.", "two"), ("4.", "three"), ("5.", "end")]


def test_multilevel_numbers():
    parts = build("|a", "|b", "|c", "|d")
    levels = "".join('<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/></w:lvl>'
                     % l for l in ((0, "decimal", "%1."), (1, "decimal", "%1.%2"), (2, "lowerLetter", "(%3)")))
    parts["word/numbering.xml"] = (
        '<w:numbering %s><w:abstractNum w:abstractNumId="0">%s</w:abstractNum><w:num w:numId="1">'
        '<w:abstractNumId w:val="0"/></w:num></w:numbering>' % (nsdecls("w"), levels)).encode()
    root = etree.fromstring(parts["word/document.xml"])
    for p, level in zip(root.iter(w("p")), (0, 1, 1, 2)):
        p.insert(0, parse_xml('<w:pPr %s><w:numPr><w:ilvl w:val="%d"/><w:numId w:val="1"/></w:numPr></w:pPr>'
                              % (nsdecls("w"), level)))
    parts["word/document.xml"] = etree.tostring(root)
    editor = Editor(parts)
    assert re.findall(r'data-num="([^"]+)"', editor.view()) == ["1.", "1.1", "1.2", "(a)"]
    assert one(editor, "insert_after", "b2", "<ol><li>x<ol><li>deeper</li></ol></li></ol>")["ok"]
    assert re.findall(r'data-num="([^"]+)"', editor.view()) == ["1.", "1.1", "1.2", "(a)", "1.3", "(a)"]


def test_table_cells_and_deletes(rich_docx):
    editor = Editor(read_docx(rich_docx))
    table = next(n for n, el in editor.blocks.items() if el.tag == w("tbl"))
    assert one(editor, "replace", table + ".1", "Changed")["ok"]
    assert "Cell 0" not in editor.text(table) and "Changed" in editor.text(table)
    assert "replace the paragraphs inside" in one(editor, "replace", table, "x")["error"]
    assert "needs a paragraph" in one(editor, "delete", table + ".1")["error"]
    assert one(editor, "delete", table)["ok"] and not reopened(editor).tables
    assert "was deleted" in one(editor, "replace", table + ".1", "x")["error"]
    section = next(n for n, el in editor.blocks.items() if el is not None
                   and el.find(".//" + w("sectPr")) is not None)
    assert "ends a section" in one(editor, "delete", section)["error"]


def test_deleting_a_cross_reference_target_warns():
    editor = Editor(build(CLAUSE, REF))
    result = one(editor, "delete", "b1")
    assert result["ok"] and "cross-reference" in result["warnings"][0]


def test_new_table_and_link():
    parts = build("|start", "|end")
    editor = Editor(parts)
    html = '<table><tr><td>A</td><td>B</td></tr></table><p>see <a href="https://example.com/x">here</a></p>'
    result = one(editor, "insert_after", "b1", html)
    assert result["ok"] and result["new_ids"] == ["b3", "b4"]
    assert reopened(editor).tables[0].style.name == "Table Grid"
    assert '<a href="https://example.com/x">here</a>' in editor.view()
    before = editor.save()["word/_rels/document.xml.rels"]
    assert one(editor, "replace", "b4", 'or <a href="https://example.com/x">there</a>')["ok"]
    assert editor.save()["word/_rels/document.xml.rels"] == before       # the link is reused


def test_outline_find_and_sections():
    editor = Editor(build("|intro", "Heading 1|One", "|a 30 days b", "Heading 2|Sub", "|c",
                          "Heading 1|Two", "|30 Days"))
    assert [(e["id"], e["last"], e["level"]) for e in editor.outline()] == [
        ("b1", "b1", None), ("b2", "b5", 1), ("b4", "b5", 2), ("b6", "b7", 1)]
    assert [e["id"] for e in editor.find("30 days")] == ["b3", "b7"]
    part = editor.view(section="b2")
    assert re.findall(r' id="(\w+)"', part) == ["b2", "b3", "b4", "b5"]
    with pytest.raises(EditError):
        editor.view(section="b3")
    flat = Editor(build(*["|t%d" % n for n in range(120)]))
    assert [(e["id"], e["last"]) for e in flat.outline()] == [
        ("b1", "b50"), ("b51", "b100"), ("b101", "b120")]


def test_edits_as_text_and_for_another_version():
    editor = Editor(build("|one"))
    edits = {"doc": editor.version, "edits": [{"action": "replace", "id": "b1", "html": "two"}]}
    assert editor.apply("```json\n%s\n```" % json.dumps(edits))[0]["ok"]
    for bad in ({**edits, "doc": "00000000"}, "{broken", {"edits": "x"}):
        with pytest.raises(EditError):
            editor.apply(bad)


def test_command_line(rich_docx, tmp_path, capsys):
    page, edits, out = tmp_path / "v.html", tmp_path / "e.json", tmp_path / "o.docx"
    assert main(["view", rich_docx, str(page), "--instructions"]) == 0
    assert 'id="b1"' in page.read_text(encoding="utf-8")
    assert main(["outline", rich_docx]) == 0 and "Heading one" in capsys.readouterr().out
    assert main(["find", rich_docx, "red 16pt"]) == 0 and capsys.readouterr().out.startswith("b3")
    good = {"action": "replace", "id": "b2", "html": "Changed"}
    edits.write_text(json.dumps([good, {"action": "delete", "id": "b999"}]), encoding="utf-8")
    assert main(["edit", rich_docx, str(edits), str(out)]) == 1 and not out.exists()
    edits.write_text(json.dumps([good]), encoding="utf-8")
    assert main(["edit", rich_docx, str(edits), str(out)]) == 0
    assert Document(str(out)).paragraphs[1].text == "Changed"


def test_web_api(rich_docx):
    with open(rich_docx, "rb") as f:
        data = f.read()
    got = view_by_ids(data, "rich.docx", {"section": None, "find": "red 16pt"})
    assert got["found"][0]["id"] == "b3" and 'id="b1"' in got["html"] and got["outline"]
    good = {"action": "replace", "id": "b2", "html": "Changed"}
    bad = {"action": "delete", "id": "b999"}
    done = edit_by_ids(data, "rich.docx", {"edits": json.dumps([good])})
    assert Document(io.BytesIO(base64.b64decode(done["docx"]))).paragraphs[1].text == "Changed"
    assert edit_by_ids(data, "rich.docx", {"edits": [good, bad]})["docx"] is None
    assert edit_by_ids(data, "rich.docx", {"edits": [good, bad], "partial": True})["docx"]
    json.dumps(done)


def test_plain_mode_nested_lists_and_strikethrough():
    parts = build("|x")
    html = ("<ul><li>a<ul><li>nested</li></ul></li><li><p>b</p><p>more</p></li></ul>"
            "<p><s>gone</s> <span style='text-decoration:line-through underline'>both</span></p>")
    rebuilt, _warnings = plain_html_to_docx(html, parts)
    b = io.BytesIO()
    write_docx(rebuilt, b)
    doc = Document(b)
    assert [p.text for p in doc.paragraphs] == ["a", "nested", "b", "more", "gone both"]
    assert rebuilt["word/document.xml"].count(b"<w:numPr>") == 3
    runs = [r for r in doc.paragraphs[-1].runs if r.text.strip()]
    assert [(r.font.strike, r.underline) for r in runs] == [(True, None), (True, True)]


def test_readable_names_kept_things():
    editor = Editor(build(REF))
    assert readable(read_items(editor.blocks["b1"])) == "See [field: 30 days] above."


# ---- HTML as a model writes it

MONEY = ('<w:p %s><w:r><w:rPr><w:rFonts w:ascii="Georgia"/><w:sz w:val="22"/></w:rPr>'
         '<w:t>pay $5 now</w:t></w:r></w:p>')


def numbers(editor):
    """[(number, text)] of all paragraphs, read again from the saved document."""
    again = Editor(read_docx(io.BytesIO(saved_bytes(editor))))
    labels = again.numbering.labels(again.body)
    return [(labels.get(p, ""), readable(read_items(p))) for p in again.body.iter(w("p"))]


def saved_bytes(editor):
    b = io.BytesIO()
    write_docx(editor.save(), b)
    return b.getvalue()


def test_redline_becomes_a_tracked_change():
    editor = Editor(build(MONEY, MONEY))
    html = "<p>pay <del>$5</del><ins>$9</ins> now</p>"
    result = one(editor, "replace", "b1", html)
    assert result["ok"] and result["warnings"] == []
    assert result["after"] == "pay [deleted: $5][inserted: $9] now"
    p = editor.blocks["b1"]
    old, new = p.find(w("del")), p.find(w("ins"))
    assert old.findtext(".//" + w("delText")) == "$5" and new.findtext(".//" + w("t")) == "$9"
    for change in (old, new):                       # looks like the text around it
        assert change.find(".//" + w("rFonts")).get(w("ascii")) == "Georgia"
        assert change.find(".//" + w("sz")).get(w("val")) == "22"
    assert "tracked changes" in one(editor, "replace", "b1", "<p>x</p>")["error"]
    assert one(editor, "replace", "b2", html)["ok"]
    ids = [c.get(w("id")) for c in editor.body.iter(w("ins"), w("del"))]
    assert len(ids) == 4 == len(set(ids))
    assert reopened(editor).paragraphs[0].text == "pay  now"        # python-docx skips changes


def test_redline_keeps_footnotes_and_bookmarks():
    editor = Editor(build(CLAUSE))
    html = ('<p>Payment is due in <b><del>30 days</del><ins>45 days</ins></b> of invoice'
            '<del><img id="b1.k1"></del>.</p>')
    assert one(editor, "replace", "b1", html)["ok"]
    p = editor.blocks["b1"]
    assert [d.find(".//" + w("footnoteReference")) is not None for d in p.iter(w("del"))] == [False, True]
    assert len(list(p.iter(w("bookmarkStart")))) == len(list(p.iter(w("bookmarkEnd")))) == 1
    linked = one(Editor(build(MONEY)), "replace", "b1", '<p><del><a href="https://x.y">a</a></del></p>')
    assert "link" in linked["error"]


@pytest.mark.parametrize("html,found", [
    ("<mark>$5</mark>", '<w:highlight w:val="yellow"/>'),
    ('<span style="background-color:#FFFF00">$5</span>', '<w:highlight w:val="yellow"/>'),
    ('<span style="background-color:#ffe599">$5</span>', 'w:fill="FFE599"'),
    ('<span style="font-variant:small-caps">$5</span>', "<w:smallCaps/>")])
def test_new_formatting_is_not_lost(html, found):
    editor = Editor(build(MONEY))
    result = one(editor, "replace", "b1", "<p>pay %s now</p>" % html)
    xml = etree.tostring(editor.blocks["b1"]).decode()
    assert result["ok"] and result["warnings"] == [] and xml.count(found) == 1
    assert xml.count('w:ascii="Georgia"') == 3


LIST = ("List Number|one", "List Number|two", "|Intro")


@pytest.mark.parametrize("name,html,labels", [
    ("b3", "<ol><li>a</li><li>b</li></ol><p>x</p><ol><li>c</li></ol>", "1. 2. - 1. 2. - 1."),
    ("b3", '<ol start="5"><li>a</li></ol><ol type="a"><li>b</li></ol>', "1. 2. - 5. a."),
    ("b2", "<ol><li>a</li></ol>", "1. 2. 3. -"),                    # goes on with the list
    ("b2", '<ol start="3"><li>a</li></ol>', "1. 2. 3. -"),
    ("b2", '<ol start="8"><li>a</li></ol>', "1. 2. 8. -"),
    ("b2", "<ul><li>a</li></ul>", "1. 2. \u2022 -"),
    ("b2", "<p>x</p><ol><li>a</li></ol>", "1. 2. 3. 1. -"),         # <p> next to an item is an item
    ("b3", "<ol><li>a<ol><li>b</li></ol></li><li>c</li></ol>", "1. 2. - 1. a. 2.")])
def test_new_lists_have_their_own_numbers(name, html, labels):
    editor = Editor(build(*LIST))
    before = editor.parts["word/numbering.xml"]
    assert one(editor, "insert_after", name, html)["ok"]
    assert " ".join(n or "-" for n, _text in numbers(editor)) == labels
    if labels == "1. 2. 3. -":
        assert editor.save()["word/numbering.xml"] == before        # no unused definitions


def test_a_new_list_does_not_renumber_lists_after_it():
    editor = Editor(build("|Intro", "|Middle", *LIST))
    assert one(editor, "insert_after", "b1", "<ol><li>a</li><li>b</li></ol>")["ok"]
    assert one(editor, "insert_after", "b2", "<ol><li>c<ol><li>d</li></ol></li></ol>")["ok"]
    assert [n for n, _t in numbers(editor)] == ["", "1.", "2.", "", "1.", "a.", "1.", "2.", ""]


def test_merged_rows_in_a_new_table():
    editor = Editor(build("|T"))
    html = '<table><tr><td rowspan="2">A</td><td>b</td></tr><tr><td>c</td></tr></table>'
    assert one(editor, "insert_after", "b1", html)["ok"]
    table = reopened(editor).tables[0]
    assert table.cell(0, 0)._tc is table.cell(1, 0)._tc and table.cell(1, 1).text == "c"


def test_plain_mode_numbers_deeper_levels_the_template_lacks():
    parts, warnings = plain_html_to_docx(
        "<ol><li>a<ol><li>b</li></ol></li></ol><ul><li>c<ul><li>d</li></ul></li></ul>", build("|T"))
    editor = Editor(parts)
    assert warnings == [] and [n for n, _t in numbers(editor)] == ["1.", "a.", "\u2022", "\u2022"]
