import io

from docx import Document
from docx.shared import Pt, RGBColor

from docx_html import (compare_packages, docx_to_html, html_to_docx, read_docx,
                       write_docx)


def roundtrip(path):
    original = read_docx(path)
    html, stats = docx_to_html(original)
    rebuilt, warnings = html_to_docx(html)
    return original, html, rebuilt, warnings, stats


def test_rich_document_is_lossless(rich_docx):
    original, _html, rebuilt, warnings, _stats = roundtrip(rich_docx)
    assert compare_packages(original, rebuilt) == []
    assert warnings == []
    assert list(original) == list(rebuilt)


def test_other_generator_is_lossless(textutil_docx):
    original, _html, rebuilt, _warnings, _stats = roundtrip(textutil_docx)
    assert compare_packages(original, rebuilt) == []


def test_untouched_parts_are_byte_identical(rich_docx):
    original, _html, rebuilt, _w, _s = roundtrip(rich_docx)
    for name in ("word/numbering.xml", "word/theme/theme1.xml", "[Content_Types].xml"):
        if name in original:
            assert original[name] == rebuilt[name]
    media = [n for n in original if n.startswith("word/media/")]
    assert media and all(original[n] == rebuilt[n] for n in media)


def test_html_shows_real_css(rich_docx):
    _o, html, _r, _w, stats = roundtrip(rich_docx)
    assert 'class="Heading1"' in html
    assert "font-weight:bold" in html
    assert "color:#C00000" in html
    assert "font-size:16pt" in html
    assert "text-align:center" in html
    assert "--w-tabs:" in html
    assert 'id="section-2"' in html and 'id="header1"' in html
    assert stats.total > 0


def test_edits_in_html_reach_the_docx(rich_docx, tmp_path):
    _o, html, _r, _w, _s = roundtrip(rich_docx)
    html = html.replace("Heading one", "Changed heading")
    html = html.replace("color:#C00000", "color:#0000FF")
    new = ('<p class="Heading1">Written in HTML</p>\n'
           '<p><span style="font-weight:bold;color:#00AA00;font-size:14pt">styled</span> plain</p>\n')
    marker = "Changed heading</span></p>\n"
    assert marker in html
    html = html.replace(marker, marker + new)
    parts, _warnings = html_to_docx(html)
    out = tmp_path / "edited.docx"
    write_docx(parts, str(out))

    doc = Document(str(out))
    texts = [p.text for p in doc.paragraphs]
    assert "Changed heading" in texts
    added = doc.paragraphs[texts.index("Written in HTML")]
    assert added.style.name == "Heading 1"
    styled = doc.paragraphs[texts.index("styled plain")].runs[0]
    assert styled.bold and styled.font.size == Pt(14)
    assert styled.font.color.rgb == RGBColor(0x00, 0xAA, 0x00)
    recolored = [r for p in doc.paragraphs for r in p.runs if "red 16pt" in r.text][0]
    assert recolored.font.color.rgb == RGBColor(0x00, 0x00, 0xFF)


def test_rebuilt_file_opens(rich_docx, tmp_path):
    _o, _h, rebuilt, _w, _s = roundtrip(rich_docx)
    out = tmp_path / "rebuilt.docx"
    write_docx(rebuilt, str(out))
    doc = Document(str(out))
    assert len(doc.sections) == 2
    assert doc.sections[1].header.paragraphs[0].text == "Header for section two"
    assert len(doc.tables) == 1 and len(doc.inline_shapes) == 1


def test_wrappers_images_and_tables_are_native(rich_docx):
    _o, html, _r, _w, stats = roundtrip(rich_docx)
    for needle in ('<ins data-w="ins"', '<del data-w="del"', 'data-w="delText"',
                   'data-w="fldSimple"', 'data-w="sdtContent"', "<img ",
                   'class="TableGrid"', "width:144pt", 'type="text/x-docx-styles"',
                   ".Heading1::run {"):
        assert needle in html, needle
    assert "w:ins" not in stats.json_tags and "w:sdt" not in stats.json_tags


def test_style_edit_in_css_reaches_styles_xml(rich_docx, tmp_path):
    _o, html, _r, _w, _s = roundtrip(rich_docx)
    marker = ".Heading1::run {\n"
    assert marker in html
    html = html.replace(marker, marker + "  font-style:italic;\n")
    parts, _warnings = html_to_docx(html)
    out = tmp_path / "restyled.docx"
    write_docx(parts, str(out))
    assert Document(str(out)).styles["Heading 1"].font.italic is True


def test_tolerant_html_parser_still_round_trips(rich_docx):
    original = read_docx(rich_docx)
    html, _stats = docx_to_html(original)
    sloppy = html.replace("<body>", "<body>&nbsp;", 1)      # no longer well-formed XML
    rebuilt, _warnings = html_to_docx(sloppy)
    assert compare_packages(original, rebuilt) == []
