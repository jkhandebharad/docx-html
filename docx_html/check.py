"""Checks that a conversion did not lose text.

The converters cannot know about every construct a Word file may hold, so
each plain conversion is followed by an independent comparison of the text
that went in with the text that came out. The readers here do not share code
with the converters on purpose.

    docx_paragraphs(parts)        text of every paragraph of the document body
    html_paragraphs(html)         the same for plain HTML
    missing_text(before, after)   messages for text that did not come through
    html_text_reached(html, parts)  messages if HTML text is not in the document
    check_document(parts)         every check, for one Word file
"""
from collections import Counter

from lxml import etree

from .package import main_part
from .xmljson import W, parser, w

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
FALLBACK = "{%s}Fallback" % MC
# Not part of the visible body text of the paragraph that holds them.
APART = {w("del"), w("moveFrom"), w("pict"), w("drawing"), w("object"), w("rPr"), w("pPr"),
         w("instrText"), w("delText"), "{%s}AlternateContent" % MC}
AS_TEXT = {w("tab"): "\t", w("ptab"): "\t", w("br"): "\n", w("cr"): "\n",
           w("noBreakHyphen"): "\u2011", w("softHyphen"): "\u00ad"}
HTML_PARAGRAPHS = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "li"}
# <del> is a deleted tracked change: its text is not part of the result.
HTML_APART = {"script", "style", "head", "title", "header", "footer", "x-ml", "del"}


def _clean(text):
    return " ".join(text.replace("\t", "\u21e5").replace("\n", "\u21b5").split())


def _docx_text(el, out):
    for child in el:
        if not isinstance(child.tag, str) or child.tag in APART:
            continue
        if etree.QName(child).namespace == MATH:
            continue
        if child.tag == w("t"):
            out.append(child.text or "")
        elif child.tag in AS_TEXT:
            out.append(AS_TEXT[child.tag])
        elif child.tag == w("sym"):
            try:
                out.append(chr(int(child.get(w("char")) or "", 16)))
            except ValueError:
                pass
        else:
            _docx_text(child, out)


def _body(parts):
    root = etree.fromstring(parts[main_part(parts)], parser())
    return root.find(w("body"))


def _shown(p):
    """False for paragraphs of a deleted change or of a shape's second copy."""
    return not any(a.tag in (FALLBACK, w("del"), w("moveFrom")) for a in p.iterancestors())


def docx_paragraphs(parts):
    """Text of every paragraph in the body, text boxes included, empty ones left out."""
    out = []
    body = _body(parts)
    for p in (body.iter(w("p")) if body is not None else ()):
        if _shown(p):
            pieces = []
            _docx_text(p, pieces)
            text = _clean("".join(pieces))
            if text:
                out.append(text)
    return out


def _local(el):
    return etree.QName(el).localname.lower() if isinstance(el.tag, str) else ""


def _html_text(el, out):
    if el.text:
        out.append(el.text)
    for child in el:
        tag = _local(child)
        if tag == "br":
            out.append("\n")
        elif tag and tag not in HTML_APART and "docx-object" not in (child.get("class") or "").split():
            _html_text(child, out)
        if child.tail:
            out.append(child.tail)


def _html_body(html):
    import lxml.html
    if isinstance(html, bytes):
        html = html.decode("utf-8", "replace")
    page = lxml.html.document_fromstring(html)
    return next((el for el in page.iter() if _local(el) == "body"), page)


def html_paragraphs(html):
    out = []
    for el in _html_body(html).iter():
        if _local(el) in HTML_PARAGRAPHS and not any(
                _local(a) in HTML_APART for a in el.iterancestors()):
            pieces = []
            _html_text(el, pieces)
            text = _clean("".join(pieces))
            if text:
                out.append(text)
    return out


def _sample(text):
    return text if len(text) <= 60 else text[:57] + "..."


def missing_text(before, after, source="the document", target="the HTML"):
    """Messages for paragraphs whose text is in `before` but not in `after`."""
    lost = Counter(before) - Counter(after)
    new = Counter(after) - Counter(before)
    out = []
    if lost:
        first = next(t for t in before if t in lost)
        out.append("text check: %d paragraph(s) of %s did not reach %s unchanged; first: \"%s\""
                   % (sum(lost.values()), source, target, _sample(first)))
    if new and not lost:
        first = next(t for t in after if t in new)
        out.append("text check: %s has %d paragraph(s) that %s does not; first: \"%s\""
                   % (target, sum(new.values()), source, _sample(first)))
    return out


BLOCKS = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "ul", "ol", "div", "section",
          "article", "table", "thead", "tbody", "tfoot", "tr", "td", "th", "blockquote",
          "pre", "main", "body", "figure", "aside", "nav"}


def _html_chunks(el, chunks, current):
    """Text of the page cut at block boundaries, white space removed."""
    def cut():
        text = "".join("".join(current).split())
        if text:
            chunks.append(text)
        current.clear()

    if el.text:
        current.append(el.text)
    for child in el:
        tag = _local(child)
        if tag and tag not in HTML_APART and "docx-object" not in (child.get("class") or "").split():
            if tag in BLOCKS:
                cut()
                _html_chunks(child, chunks, current)
                cut()
            else:
                _html_chunks(child, chunks, current)
        if child.tail:
            current.append(child.tail)
    return chunks


def html_text_reached(html, parts):
    """Messages if text written in the HTML is not in the Word document.

    Works for any HTML: every block of text must be found in the document,
    in order, ignoring white space. Text the document has in addition (from
    objects of the template) is fine."""
    current = []
    chunks = _html_chunks(_html_body(html), [], current)
    rest = "".join("".join(current).split())
    if rest:
        chunks.append(rest)
    have = []
    body = _body(parts)
    for t in (body.iter(w("t")) if body is not None else ()):
        if not any(a.tag in (FALLBACK, w("del"), w("moveFrom")) for a in t.iterancestors()):
            have.append(t.text or "")
    have = "".join("".join(have).split())
    at, lost = 0, []
    for chunk in chunks:
        found = have.find(chunk, at)
        if found < 0:
            lost.append(chunk)
        else:
            at = found + len(chunk)
    if lost:
        return ["text check: %d block(s) of text in the HTML are not in the Word document; "
                "first: \"%s\"" % (len(lost), _sample(lost[0]))]
    return []


def check_document(parts):
    """Run every check on one Word file. Returns a list of problems (empty = fine)."""
    from .compare import compare_packages
    from .plain import docx_to_plain_html, plain_html_to_docx
    from .to_docx import html_to_docx
    from .to_html import docx_to_html

    problems = []
    text, _stats = docx_to_html(parts)
    rebuilt, _warnings = html_to_docx(text)
    diffs = compare_packages(parts, rebuilt)
    if diffs:
        problems.append("exact copy: %d difference(s); first: %s" % (len(diffs), diffs[0]))

    html, notes = docx_to_plain_html(parts)
    problems += ["plain HTML: " + n for n in notes]
    again, warnings = plain_html_to_docx(html, parts)
    problems += ["plain HTML back to Word: " + m for m in warnings]
    problems += ["plain HTML back to Word: " + m for m in missing_text(
        docx_paragraphs(parts), docx_paragraphs(again), "the document", "the rebuilt document")]
    for name, data in again.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                etree.fromstring(data, parser())
            except etree.XMLSyntaxError as error:
                problems.append("plain HTML back to Word: %s is not valid XML (%s)" % (name, error))
    seen = []
    return [p for p in problems if not (p in seen or seen.append(p))]
