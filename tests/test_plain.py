import io
import re

import pytest
from docx import Document

from docx_html import docx_to_plain_html, plain_html_to_docx, read_docx, write_docx
from docx_html.server import convert_to_docx, convert_to_html


def opened(parts):
    buffer = io.BytesIO()
    write_docx(parts, buffer)
    buffer.seek(0)
    return Document(buffer)


def test_plain_html_has_no_document_data(rich_docx):
    html, _notes = docx_to_plain_html(read_docx(rich_docx))
    body = html[html.index("<body>"):]
    assert "<script" not in body and "x-ml" not in body
    assert set(re.findall(r"data-[a-z-]+", body)) <= {"data-list"}
    assert not re.search(r'[:=]["\']?[\[{]', re.sub(r'src="data:[^"]*"', "", body))
    assert "rsid" not in body and "word/" not in body
    assert 'class="Heading1"' in body and "font-weight:bold" in body


def test_round_trip_keeps_content_and_template_parts(rich_docx):
    original = read_docx(rich_docx)
    html, _notes = docx_to_plain_html(original)
    rebuilt, warnings = plain_html_to_docx(html, original)
    assert warnings == []
    for name, data in original.items():
        if name not in ("word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml"):
            assert rebuilt[name] == data, name
    before, after = Document(rich_docx), opened(rebuilt)
    old, new = [p.text for p in before.paragraphs], [p.text for p in after.paragraphs]
    assert new[:11] == old[:11] and new[-1] == old[-1]
    # python-docx cannot see text inside tracked changes and content controls;
    # plain mode accepts the changes and keeps the text.
    assert "inserted1" in new and "inside control" in new and "removed" not in "".join(new)
    assert ([p.style.name for p in after.paragraphs][:11]
            == [p.style.name for p in before.paragraphs][:11])
    assert len(after.sections) == len(before.sections)
    assert after.sections[0].header.paragraphs[0].text == before.sections[0].header.paragraphs[0].text
    assert len(after.inline_shapes) == len(before.inline_shapes)
    again, _notes = docx_to_plain_html(rebuilt)
    assert re.sub(r"\n+", "\n", again) == re.sub(r"\n+", "\n", html)


def test_edits_in_plain_html_reach_the_document(rich_docx):
    original = read_docx(rich_docx)
    html, _notes = docx_to_plain_html(original)
    html = html.replace("Heading one", "Another case").replace("font-size:16pt", "font-size:20pt")
    doc = opened(plain_html_to_docx(html, original)[0])
    assert "Another case" in [p.text for p in doc.paragraphs]
    assert any(r.font.size and r.font.size.pt == 20 for p in doc.paragraphs for r in p.runs)


def test_free_form_html_with_a_template(rich_docx):
    html = """<html><body>
      <h1>Title here</h1>
      <p style="font-size:16px; color:red; text-align:center">Hello <b>bold <i>both</i></b>
         and <a href="https://example.com">a link</a></p>
      <ul><li>one</li><li>two</li></ul>
      <table><tr><td>A</td><td colspan="2" style="border:1px solid black">B</td></tr></table>
      <p class="NoSuchStyle" style="--w-pBdr:[1];float:left" data-a='{"w:x":"1"}'>last</p>
    </body></html>"""
    parts, warnings = plain_html_to_docx(html, read_docx(rich_docx))
    doc = opened(parts)
    texts = [p.text for p in doc.paragraphs]
    assert texts == ["Title here", "Hello bold both and a link", "one", "two", "last"]
    assert doc.paragraphs[0].style.name == "Heading 1"
    hello = doc.paragraphs[1]
    assert hello.alignment == 1 and hello.runs[0].font.size.pt == 12
    assert [(r.text, r.bold, r.italic) for r in hello.runs[:3]] == [
        ("Hello ", None, None), ("bold ", True, None), ("both", True, True)]
    xml = parts["word/document.xml"].decode("utf-8")
    assert xml.count("<w:numPr>") == 2 and "<w:hyperlink" in xml
    assert xml.count("<w:gridCol") == 3 and 'w:x="1"' not in xml
    assert len(warnings) == 3
    assert doc.sections[0].header.paragraphs[0].text       # header came from the template


def test_web_api_needs_a_template_for_plain_html(rich_docx):
    with open(rich_docx, "rb") as f:
        data = f.read()
    result = convert_to_html(data, "rich.docx", plain=True)
    assert result["plain"] and "<script" not in result["html"]
    with pytest.raises(ValueError):
        convert_to_docx(result["html"].encode("utf-8"))
    docx, warnings = convert_to_docx(result["html"].encode("utf-8"), data, "rich.docx")
    assert docx[:2] == b"PK" and warnings == []
