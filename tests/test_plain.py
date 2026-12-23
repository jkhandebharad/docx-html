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


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SHAPE = (
    '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">'
    '<v:shape id="box1" type="#_x0000_t202" style="position:absolute;width:200pt;height:60pt">'
    '<v:textbox><w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Index No. 123</w:t></w:r></w:p>'
    '<w:p><w:r><w:t>second line</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>'
    '</w:pict></w:r><w:r><w:t>anchor text</w:t></w:r></w:p>'
    '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">'
    '<v:line id="rule1" from="0,0" to="200pt,0"/></w:pict></w:r></w:p>'
    '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr></w:pPr>'
    '<w:r><w:t>1.\tTabbed</w:t><w:noBreakHyphen/><w:t>word </w:t>'
    '<w:sym w:font="Wingdings" w:char="F06E"/><w:t> end</w:t><w:cr/><w:t>next</w:t></w:r></w:p>'
    '<w:p xmlns:odd="http://schemas.microsoft.com/office/word/2010/wordml" odd:paraId="0A0B0C0D">'
    '<w:r><w:t>generated paragraph</w:t></w:r></w:p>'
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>'
    '<w:top w:val="nil"/><w:insideH w:val="thick" w:sz="12" w:color="FF0000"/></w:tblBorders>'
    '<w:tblCellMar><w:left w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>'
    '<w:tcBorders><w:start w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>'
    '<w:tcMar><w:top w:w="60" w:type="dxa"/><w:end w:w="160" w:type="dxa"/></w:tcMar></w:tcPr>'
    '<w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')


@pytest.fixture()
def shapes_docx(rich_docx):
    """The rich sample plus a text box, a line shape, element characters,
    border and cell-margin forms, and a paragraph that redeclares a prefix."""
    parts = dict(read_docx(rich_docx))
    xml = parts["word/document.xml"].decode("utf-8")
    at = xml.index(">", xml.index("<w:body")) + 1
    parts["word/document.xml"] = (xml[:at] + SHAPE + xml[at:]).encode("utf-8")
    return parts


def test_text_boxes_and_shapes_point_at_the_template(shapes_docx):
    html, notes = docx_to_plain_html(shapes_docx)
    assert notes == []
    body = html[html.index("<body>"):]
    assert 'class="docx-textbox" data-object="1"' in body and "Index No. 123" in body
    assert 'class="docx-object" data-object="2"' in body
    assert "x-ml" not in html and "v:shape" not in html and "txbxContent" not in html
    edited = html.replace("Index No. 123", "Index No. 999")
    parts, warnings = plain_html_to_docx(edited, shapes_docx)
    assert warnings == []
    xml = parts["word/document.xml"].decode("utf-8")
    assert "Index No. 999" in xml and "Index No. 123" not in xml
    assert xml.count("<w:txbxContent>") == 1 and xml.count("<v:line") == 1
    assert xml.index("<w:txbxContent>") < xml.index("anchor text") < xml.index("<v:line")
    assert 'type="#_x0000_t202"' in xml and "second line" in xml
    opened(parts)
    again, _notes = docx_to_plain_html(parts)
    assert re.sub(r"\n+", "\n", again) == re.sub(r"\n+", "\n", edited)


def test_unknown_object_numbers_keep_the_text(shapes_docx, rich_docx):
    html, _notes = docx_to_plain_html(shapes_docx)
    parts, warnings = plain_html_to_docx(html, read_docx(rich_docx))    # template has no shapes
    xml = parts["word/document.xml"].decode("utf-8")
    assert "Index No. 123" in xml and "txbxContent" not in xml
    assert any("text box" in w for w in warnings) and any("object" in w for w in warnings)


def test_element_characters_borders_and_cell_padding(shapes_docx):
    html, notes = docx_to_plain_html(shapes_docx)
    assert notes == []
    body = html[html.index("<body>"):]
    assert '1.<span class="docx-tab">' in body and "Tabbed\u2011word" in body
    assert "Wingdings" in body and "\uf06e" in body
    assert "border-bottom:0.75pt solid" in body and "padding-bottom:1pt" in body
    assert "border-top:none" in body and "--w-border-insideH:1.5pt solid #FF0000" in body
    assert "--w-cell-padding-left:5pt" in body
    assert "border-left:0.5pt solid #000000" in body
    assert "padding-top:3pt" in body and "padding-right:8pt" in body
    assert ">generated paragraph<" in body
    parts, warnings = plain_html_to_docx(html, shapes_docx)
    assert warnings == []
    xml = parts["word/document.xml"].decode("utf-8")
    assert '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/>' in xml
    assert '<w:top w:val="nil"' in xml and "<w:tcMar>" in xml and "<w:tblCellMar>" in xml
    assert '<w:rFonts w:ascii="Wingdings"' in xml
    assert opened(parts).paragraphs[2].text.startswith("1.\tTabbed\u2011word")


def test_text_check_reports_text_that_did_not_come_through(rich_docx):
    from docx_html import check_document
    parts = dict(read_docx(rich_docx))
    assert check_document(parts) == []
    xml = parts["word/document.xml"].decode("utf-8")
    at = xml.index(">", xml.index("<w:body")) + 1
    ruby = ('<w:p><w:r><w:t>before </w:t></w:r><w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>top</w:t>'
            '</w:r></w:rt><w:rubyBase><w:r><w:t>BASEWORD</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>')
    parts["word/document.xml"] = (xml[:at] + ruby + xml[at:]).encode("utf-8")
    html, notes = docx_to_plain_html(parts)
    assert "BASEWORD" not in html                    # no plain form for this yet ...
    assert any(n.startswith("text check: 1 paragraph(s)") and "before" in n for n in notes)
    problems = check_document(parts)                 # ... and the check says so
    assert any("text check" in p for p in problems)
    assert not any(p.startswith("exact copy") for p in problems)


def test_text_check_on_the_way_back(rich_docx):
    template = read_docx(rich_docx)
    good = "<p>kept</p><table><tr><td>cell</td></tr></table>"
    assert plain_html_to_docx(good, template)[1] == []
    bad = "<div><p>kept</p><table><tr><span>Lost words</span><td>cell</td></tr></table></div>"
    _parts, warnings = plain_html_to_docx(bad, template)       # text outside any cell
    assert len(warnings) == 1 and "Lostwords" in warnings[0]


def test_check_command(rich_docx, tmp_path, capsys):
    from docx_html.__main__ import main
    assert main(["check", str(rich_docx)]) == 0
    broken = tmp_path / "broken.docx"
    broken.write_bytes(b"not a word file")
    assert main(["check", str(tmp_path)]) == 1
    out = capsys.readouterr().out
    assert "ok " in out and "PROBLEM" in out and "1 file(s) checked, 1 with problems" in out
