"""Formatting the model cannot see (letter spacing, language ...) stays with its words."""
import copy
import io

import docx
import pytest
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_html import WholeDocument, read_docx
from docx_html.audit import baseline
from docx_html.chat import to_bytes


def spaced(run, value):
    el = OxmlElement("w:spacing")
    el.set(qn("w:val"), str(value))
    run._r.get_or_add_rPr().append(el)


@pytest.fixture
def parts(tmp_path):
    d = docx.Document()
    p = d.add_paragraph()
    for text, value in (("At the time of the accident, ", None), ("Plaintiff, JANE SAMPLE", -3), (", was a resident", None),
                        (" of Kings", 0), (".", -3)):
        run = p.add_run(text)
        if value is not None:
            spaced(run, value)
    p = d.add_paragraph()
    spaced(p.add_run("\t"), -3)
    p.add_run("Date Filed:")
    d.save(tmp_path / "s.docx")
    return read_docx(str(tmp_path / "s.docx"))


def pieces(parts, n=0):
    out = []
    for run in docx.Document(io.BytesIO(to_bytes(parts))).paragraphs[n].runs:
        el = run._r.find(".//" + qn("w:spacing"))
        value = None if el is None else el.get(qn("w:val"))
        if out and out[-1][1] == value:
            out[-1] = (out[-1][0] + run.text, value)
        else:
            out.append((run.text, value))
    return out


def replace(parts, html, name="b1"):
    doc = WholeDocument(parts)
    [result] = doc.apply([{"action": "replace", "id": name, "html": html}])
    assert result["ok"], result
    return doc.save()


def test_writing_every_paragraph_back_changes_nothing(parts):
    report = baseline(parts)["ids"]
    assert report["lost_count"] == 0, report["lost"]


def test_changed_words_take_the_spacing_of_what_they_replace(parts):
    after = replace(parts, "<p>At the time of the accident, Plaintiff, MARY ANN MAJOR, was a resident of Queens.</p>")
    assert pieces(after) == [("At the time of the accident, ", None), ("Plaintiff, MARY ANN MAJOR", "-3"),
                             (", was a resident", None), (" of Queens", "0"), (".", "-3")]


def test_visible_formatting_still_wins(parts):
    after = replace(parts, "<p>At the time of the accident, Plaintiff, <b>JANE SAMPLE</b>, was a resident of Kings.</p>")
    d = docx.Document(io.BytesIO(to_bytes(after)))
    assert [r.text for r in d.paragraphs[0].runs if r.bold] == ["JANE SAMPLE"]
    assert "".join(t for t, _v in pieces(after)) == d.paragraphs[0].text


def test_the_original_is_not_shared(parts):
    before = copy.deepcopy(parts)
    replace(parts, "<p>\tFiled:</p>", "b2")
    assert parts == before
