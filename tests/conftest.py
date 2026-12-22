"""Sample documents generated on the fly (no binary fixtures in the repo)."""
import io
import shutil
import struct
import subprocess
import zlib

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

TRACKED = (
    '<w:p %s><w:ins w:id="901" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins>'
    '<w:del w:id="902" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>deleted</w:delText></w:r></w:del>'
    '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>')
CONTROL = (
    '<w:sdt %s><w:sdtPr><w:alias w:val="Field"/></w:sdtPr><w:sdtContent>'
    '<w:p><w:r><w:t>inside control</w:t></w:r></w:p></w:sdtContent></w:sdt>')


def _png():
    def chunk(kind, data):
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))
    raw = b"".join(b"\x00" + b"\xcc\x33\x33" * 8 for _ in range(8))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 8, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


@pytest.fixture(scope="session")
def rich_docx(tmp_path_factory):
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Header for section one"
    d.sections[0].footer.paragraphs[0].text = "Footer for section one"
    d.add_heading("Document title", 0)
    d.add_heading("Heading one", 1)
    p = d.add_paragraph("Plain text, ")
    p.add_run("bold").bold = True
    r = p.add_run(" red 16pt Georgia ")
    r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    r.font.size = Pt(16)
    r.font.name = "Georgia"
    r = p.add_run("italic underlined")
    r.italic = True
    r.underline = True
    p.add_run("  two  spaces  kept  ")
    p = d.add_paragraph("Centered, indented, spaced")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    f = p.paragraph_format
    f.left_indent = Inches(0.5)
    f.first_line_indent = Inches(-0.25)
    f.space_after = Pt(12)
    f.line_spacing = 1.5
    p = d.add_paragraph("Name\tValue\tEnd")
    p.paragraph_format.tab_stops.add_tab_stop(Inches(2))
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    d.add_paragraph("A bullet", style="List Bullet")
    d.add_paragraph("A number", style="List Number")
    t = d.add_table(rows=2, cols=3, style="Table Grid")
    for i, cell in enumerate(t.rows[0].cells):
        cell.text = "Cell %d" % i
    t.cell(1, 0).merge(t.cell(1, 1)).text = "Merged"
    d.add_picture(io.BytesIO(_png()), width=Inches(1))
    d.add_page_break()
    s = d.add_section(WD_SECTION.NEW_PAGE)
    s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = s.page_height, s.page_width
    s.header.is_linked_to_previous = False
    s.header.paragraphs[0].text = "Header for section two"
    d.add_heading("Landscape section", 2)
    last = d.add_paragraph("Last paragraph.")
    last._p.addprevious(parse_xml(TRACKED % nsdecls("w")))
    last._p.addprevious(parse_xml(CONTROL % nsdecls("w")))
    if hasattr(d, "add_comment"):
        d.add_comment(runs=last.runs, text="A review comment", author="Reviewer")
    path = tmp_path_factory.mktemp("docx") / "rich.docx"
    d.save(str(path))
    return str(path)


@pytest.fixture(scope="session")
def textutil_docx(tmp_path_factory):
    """A document from a different generator (macOS textutil)."""
    if not shutil.which("textutil"):
        pytest.skip("textutil not available")
    folder = tmp_path_factory.mktemp("textutil")
    src = folder / "in.html"
    src.write_text(
        "<html><body><h1>Title</h1><p>Some <b>bold</b> and <i>italic</i> "
        "<span style='color:#0000cc;font-size:20px'>blue</span> text.</p>"
        "<ul><li>one</li><li>two</li></ul>"
        "<table border='1'><tr><td>a</td><td>b</td></tr></table></body></html>",
        encoding="utf-8")
    out = folder / "textutil.docx"
    subprocess.run(["textutil", "-convert", "docx", "-output", str(out), str(src)], check=True)
    return str(out)
