"""What happens to the HTML a language model writes when a lawyer asks for a change.

Each case is a request a lawyer or assistant might make, written as the HTML
a model would plausibly produce, and what the Word document must then contain.
GAPS lists the cases that do not work yet: "warned" means the user is told,
"silent" means the result is wrong or weaker and nothing says so. A gap that
starts working makes its test fail, so the list stays honest.
"""
import base64
import io
import re
import struct
import zlib

import pytest
from docx import Document

from docx_html import plain_html_to_docx, read_docx, write_docx


def _png():
    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xffffffff))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"\x00\xff\x00\x00\xff\x00\x00" * 2)) + chunk(b"IEND", b""))


PNG = "data:image/png;base64," + base64.b64encode(_png()).decode()
has = lambda s: (lambda x, doc: s in x)                                   # noqa: E731
hasnt = lambda s: (lambda x, doc: s not in x)                             # noqa: E731
rx = lambda s: (lambda x, doc: re.search(s, x, re.S) is not None)         # noqa: E731
texts = lambda want: (lambda x, doc: [p.text for p in doc.paragraphs if p.text] == want)  # noqa: E731


def case(name, html, *checks):
    CASES.append((name, html, checks))


CASES = []
def case(name, html, *checks): CASES.append((name, html, checks))
has = lambda s: (lambda x, doc: s in x)
hasnt = lambda s: (lambda x, doc: s not in x)
rx = lambda s: (lambda x, doc: re.search(s, x, re.S) is not None)
texts = lambda want: (lambda x, doc: [p.text for p in doc.paragraphs if p.text] == want)

# ---- tables / reports
case("damages table, amounts right-aligned in cell", '<table><tr><td>Medical</td><td style="text-align:right">$1,000</td></tr></table>', rx(r'<w:jc w:val="right"/>'))
case("right-align via <p> inside cell", '<table><tr><td><p style="text-align:right">$1,000</p></td></tr></table>', rx(r'<w:jc w:val="right"/>'))
case("bold total row via <th>", '<table><tr><th>Total</th></tr></table>', rx(r"<w:b/>"))
case("merged cells colspan", '<table><tr><td colspan="2">A</td></tr><tr><td>b</td><td>c</td></tr></table>', has('<w:gridSpan w:val="2"/>'))
case("merged cells rowspan", '<table><tr><td rowspan="2">A</td><td>b</td></tr><tr><td>c</td></tr></table>', has("<w:vMerge"))
case("table border via border=1 attribute", '<table border="1"><tr><td>a</td></tr></table>', rx("tblBorders|tcBorders"))
case("table borders via <style> td{border}", '<style>td{border:1px solid #000}</style><table><tr><td>a</td></tr></table>', rx("tblBorders|tcBorders"))
case("table width 100%", '<table style="width:100%"><tr><td>a</td></tr></table>', rx(r'w:type="pct"'))
case("column widths in %", '<table><tr><td style="width:30%">a</td><td style="width:70%">b</td></tr></table>', rx(r'<w:tcW[^>]*pct'))
case("column widths in inches", '<table><tr><td style="width:2in">a</td><td style="width:4in">b</td></tr></table>', has('w:w="2880"'))
case("status cell colour (report)", '<table><tr><td style="background-color:#FFC7CE;color:#9C0006">Overdue</td></tr></table>', has('w:fill="FFC7CE"'), has('w:val="9C0006"'))
case("cell vertical-align middle", '<table><tr><td style="vertical-align:middle">a</td></tr></table>', has("<w:vAlign"))
case("nested table", '<table><tr><td><table><tr><td>inner</td></tr></table></td></tr></table>', lambda x, d: x.count("<w:tbl>") == 2)
case("table caption text kept", '<table><caption>Table 1</caption><tr><td>a</td></tr></table>', has("Table 1"))
case("header row repeats (thead)", '<table><thead><tr><th>H</th></tr></thead><tbody><tr><td>a</td></tr></tbody></table>', has("<w:tblHeader"))
case("signature block: 2 cells, no borders", '<table style="border:none"><tr><td style="width:3in">______________<br>Jane Roe, Esq.</td><td style="width:3in">______________<br>John Doe</td></tr></table>', has("Jane Roe"), has("<w:br/>"))
case("signature line via bottom border", '<p style="border-bottom:1px solid black;width:3in">&nbsp;</p>', has("<w:pBdr>"))
# ---- text formatting
case("underline+bold+italic", '<p><u><b><i>x</i></b></u></p>', has("<w:b/>"), has("<w:i/>"), has('<w:u w:val="single"/>'))
case("highlight yellow span", '<p><span style="background-color:yellow">x</span></p>', rx(r"<w:highlight|w:fill=\"FFFF00\""))
case("<mark> highlight", '<p><mark>x</mark></p>', rx(r"<w:highlight|<w:shd"))
case("strike via <s>", '<p><s>old</s></p>', has("<w:strike"))
case("strike via CSS line-through", '<p><span style="text-decoration:line-through">old</span></p>', has("<w:strike"))
case("redline <del>/<ins> shown as changes", '<p>pay <del>$5</del><ins>$9</ins></p>', rx(r"<w:del |<w:strike"))
case("small caps", '<p><span style="font-variant:small-caps">Plaintiff</span></p>', has("<w:smallCaps"))
case("all caps via text-transform", '<p style="text-transform:uppercase">x</p>', has("<w:caps"))
case("font fallback list", '<p style="font-family:\'Times New Roman\', Times, serif">x</p>', has('w:ascii="Times New Roman"'))
case("font-size in em", '<p style="font-size:1.2em">x</p>', has("<w:sz "))
case("font-size in px", '<p style="font-size:16px">x</p>', has('<w:sz w:val="24"/>'))
case("colour name darkblue", '<p style="color:darkblue">x</p>', has("<w:color "))
case("colour rgba()", '<p style="color:rgba(200,0,0,1)">x</p>', has("<w:color "))
case("<font color> legacy tag", '<p><font color="red">x</font></p>', has("<w:color "))
case("superscript ordinal", '<p>1<sup>st</sup></p>', has('w:val="superscript"'))
case("styling only in <style> class", '<style>.c{color:red;font-weight:bold}</style><p class="c">x</p>', has("<w:b/>"))
# ---- paragraph layout
case("double spacing line-height:2", '<p style="line-height:2">x</p>', has('w:line="480"'))
case("line-height in pt (exact)", '<p style="line-height:24pt">x</p>', rx(r'w:line="480"'))
case("first-line indent 0.5in", '<p style="text-indent:0.5in">x</p>', has('w:firstLine="720"'))
case("hanging indent", '<p style="margin-left:0.5in;text-indent:-0.5in">(a) x</p>', has('w:hanging="720"'))
case("block quote margins", '<blockquote>quoted</blockquote>', rx(r"<w:ind |Quote"))
case("justify", '<p style="text-align:justify">x</p>', has('w:val="both"'))
case("centre via <center>", '<center>x</center>', has('w:val="center"'))
case("align attribute", '<p align="right">x</p>', has('w:val="right"'))
case("page break before exhibit (CSS)", '<p>a</p><p style="page-break-before:always">Exhibit A</p>', rx(r'pageBreakBefore|w:type="page"'))
case("page break via <br class=page-break>", '<p>a<br class="page-break"></p>', has('w:type="page"'))
case("page break via div break-after", '<div style="break-after:page"></div><p>b</p>', rx(r'pageBreakBefore|w:type="page"'))
case("keep heading with next", '<p style="page-break-after:avoid">H</p>', has("<w:keepNext"))
case("horizontal rule <hr>", '<p>a</p><hr><p>b</p>', has("<w:pBdr>"))
case("blank lines via <br><br>", '<p>a<br><br>b</p>', lambda x, d: x.count("<w:br/>") == 2)
case("spacing via several spaces/nbsp", '<p>Dated:&nbsp;&nbsp;&nbsp;&nbsp;May 1</p>', has("\u00a0\u00a0\u00a0\u00a0"))
case("<pre> keeps line breaks", '<pre>line1\nline2</pre>', rx(r"line1.*<w:br/>.*line2|line1</w:t></w:r></w:p>"))
# ---- lists / numbering
case("ol numbered", '<ol><li>a</li><li>b</li></ol>', lambda x, d: x.count("<w:numPr>") == 2)
case("nested list level", '<ul><li>a<ul><li>b</li></ul></li></ul>', has('<w:ilvl w:val="1"/>'))
case("two separate ol restart at 1", '<ol><li>a</li></ol><p>x</p><ol><li>b</li></ol>', lambda x, d: len(set(re.findall(r'<w:numId w:val="(\d+)"', x))) == 2)
case("ol start=5", '<ol start="5"><li>a</li></ol>', rx(r"startOverride|w:start"))
case("ol type=a lettered", '<ol type="a"><li>a</li></ol>', rx(r"lowerLetter"))
case("typed numbers stay text", '<p>1. First</p><p>2. Second</p>', texts(["1. First", "2. Second"]))
# ---- references, images, fields
case("external link", '<p><a href="https://example.com">site</a></p>', has("<w:hyperlink"))
case("mailto link", '<p><a href="mailto:a@b.co">mail</a></p>', has("<w:hyperlink"))
case("embedded image", '<p><img src="%s" width="100"></p>' % PNG, has("<w:drawing"))
case("image by URL", '<p><img src="https://example.com/logo.png"></p>', has("<w:drawing"))
case("footnote written as sup + note", '<p>Text<sup>1</sup></p><p><sup>1</sup> Note text</p>', has("footnoteReference"))
case("page number 'Page X of Y'", '<p>Page <span class="page-number"></span></p>', rx("fldChar|fldSimple"))
case("table of contents request", '<div class="toc"><p>Contents</p></div>', rx("TOC"))
# ---- LLM output habits
case("markdown fence around HTML", '```html\n<p>Body</p>\n```', texts(["Body"]))
case("chatty preface before HTML", 'Here is the revised letter:\n<p>Body</p>', texts(["Body"]))
case("full page with head/title", '<!DOCTYPE html><html><head><title>Demand</title></head><body><p>Body</p></body></html>', texts(["Body"]))
case("HTML comment not printed", '<p>a<!-- TODO confirm amount --></p>', texts(["a"]))
case("entities &sect; &para; &mdash; &ldquo;", '<p>&sect; 5 &para; 2 &mdash; &ldquo;q&rdquo;</p>', texts(["\u00a7 5 \u00b6 2 \u2014 \u201cq\u201d"]))
case("unclosed tags", '<p>one<p>two<b>bold', texts(["one", "twobold"]))
case("div inside p", '<p>a<div>b</div>c</p>', lambda x, d: all(t in x for t in "abc"))
case("truncated mid-tag", '<p>one</p><p style="color:re', texts(["one"]))
case("script/onclick ignored", '<p onclick="x()">a</p><script>alert(1)</script>', texts(["a"]))
case("raw XML injection ignored", '<p style=\'--w-pBdr:[1]\' data-a=\'{"w:x":"1"}\'>a</p><x-ml data-x=\'["w:p",{}]\'></x-ml>', texts(["a"]), hasnt('w:x="1"'))
case("checkbox characters", '<p>\u2610 No \u2611 Yes</p>', has("\u2611"))
case("form inputs (checkbox/text)", '<p><input type="checkbox" checked> Agree <input type="text" value="Name"></p>', rx("Name|\u2611|\u2612"))
case("header/footer written in HTML", '<header><p>CONFIDENTIAL</p></header><p>Body</p><footer><p>Page 1</p></footer>', has("CONFIDENTIAL"))
case("landscape section for wide table", '<div style="width:11in;min-height:8.5in"><p>wide</p></div>', has('w:orient="landscape"'))
case("two-column layout via flex", '<div style="display:flex"><div>Left</div><div>Right</div></div>', has("<w:tbl>"))
case("float right date", '<p style="float:right">May 1</p>', has('w:val="right"'))


GAPS = {
    # Nothing in the HTML says these are meant; the prompt has to rule them out.
    'footnote written as sup + note': 'silent',
    'table of contents request': 'silent',
    'landscape section for wide table': 'silent',
    'image by URL': 'warned',
    "page number 'Page X of Y'": 'warned',
    'header/footer written in HTML': 'warned',
    'float right date': 'warned',
    'two-column layout via flex': 'warned',
}


@pytest.fixture(scope="module")
def template(tmp_path_factory):
    """A document with one heading and one paragraph, as a small firm might upload."""
    path = tmp_path_factory.mktemp("llm") / "simple.docx"
    doc = Document()
    doc.add_heading("Title", 1)
    doc.add_paragraph("One paragraph.")
    doc.save(str(path))
    return read_docx(str(path))


@pytest.mark.parametrize("name,html,checks", CASES, ids=[c[0] for c in CASES])
def test_model_written_html(name, html, checks, template):
    parts, warnings = plain_html_to_docx(html, template)
    xml = (parts["word/document.xml"] + parts.get("word/numbering.xml", b"")).decode("utf-8")
    buffer = io.BytesIO()
    write_docx(parts, buffer)
    buffer.seek(0)
    doc = Document(buffer)                       # every result must at least open
    worked = all(check(xml, doc) for check in checks)
    if name not in GAPS:
        assert worked
    else:
        assert not worked, "this gap is closed: remove it from GAPS"
        assert bool(warnings) == (GAPS[name] == "warned")


def test_lists_work_when_the_template_has_none(template):
    parts = {k: v for k, v in template.items() if k != "word/numbering.xml"}
    rels = "word/_rels/document.xml.rels"
    parts[rels] = re.sub(rb"<Relationship [^>]*numbering[^>]*/>", b"", parts[rels])
    parts["[Content_Types].xml"] = re.sub(rb"<Override [^>]*numbering[^>]*/>", b"",
                                          parts["[Content_Types].xml"])
    out, warnings = plain_html_to_docx("<ul><li>a</li></ul><ol><li>b</li></ol>", parts)
    assert warnings == []
    assert out["word/document.xml"].count(b"<w:numPr>") == 2
    assert b'w:val="bullet"' in out["word/numbering.xml"]
    assert b"numbering.xml" in out[rels] and b"numbering+xml" in out["[Content_Types].xml"]
    buffer = io.BytesIO()
    write_docx(out, buffer)
    buffer.seek(0)
    assert [p.text for p in Document(buffer).paragraphs] == ["a", "b"]


def test_model_remarks_are_left_out_and_reported(template):
    html = "Sure! Here is the letter:\n```html\n<p>Body</p>\n```\nLet me know if you want changes."
    parts, warnings = plain_html_to_docx(html, template)
    assert b"Body" in parts["word/document.xml"] and b"Let me know" not in parts["word/document.xml"]
    assert len(warnings) == 1 and "Let me know" in warnings[0]


def test_page_style_rules_reach_the_text(template):
    html = """<html><head><style>
      body { font-family: Georgia; font-size: 11pt }
      .report td.num { text-align: right; color: #C00000 }
      @media print { p { color: blue } }
    </style></head><body><p>Plain</p>
    <table class="report"><tr><td>Fees</td><td class="num">$10</td></tr></table></body></html>"""
    parts, warnings = plain_html_to_docx(html, template)
    xml = parts["word/document.xml"].decode("utf-8")
    assert warnings == []
    # three paragraphs; each has the formatting on its run and on its paragraph mark
    assert xml.count('w:ascii="Georgia"') == 6 and xml.count('<w:sz w:val="22"/>') == 6
    assert xml.count('<w:jc w:val="right"/>') == 1 and xml.count('w:val="C00000"') == 2  # run + mark
    assert "0000FF" not in xml


def test_redline_is_a_real_tracked_change(template):
    parts, warnings = plain_html_to_docx("<p>pay <del>$5</del><ins>$9</ins></p>", template)
    xml = parts["word/document.xml"].decode("utf-8")
    assert warnings == []
    assert re.search(r"<w:del [^>]*><w:r><w:delText>\$5</w:delText></w:r></w:del>", xml)
    assert re.search(r"<w:ins [^>]*><w:r><w:t>\$9</w:t></w:r></w:ins>", xml)
