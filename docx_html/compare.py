"""Compare two DOCX packages part by part.

XML parts are compared as XML infosets: element names, attributes (order
ignored), text and child order must all match. Ignored on purpose, because
they carry no document meaning: attribute order, namespace prefix spelling,
comments/processing instructions, and whitespace between elements.
"""
from lxml import etree

from .xmljson import parser


def _kids(el):
    return [c for c in el if isinstance(c.tag, str)]


def _text(value, significant):
    if not value or (not significant and not value.strip()):
        return None
    return value


def _diff(a, b, path, out, limit):
    if len(out) >= limit:
        return
    here = "%s/%s" % (path, etree.QName(a).localname)
    if a.tag != b.tag:
        out.append("%s: element %s != %s" % (path, a.tag, b.tag))
        return
    if dict(a.attrib) != dict(b.attrib):
        out.append("%s: attributes %r != %r" % (here, dict(a.attrib), dict(b.attrib)))
    ka, kb = _kids(a), _kids(b)
    if _text(a.text, not ka) != _text(b.text, not kb):
        out.append("%s: text %r != %r" % (here, a.text, b.text))
    if len(ka) != len(kb):
        out.append("%s: %d children != %d (%s vs %s)" % (
            here, len(ka), len(kb),
            [etree.QName(k).localname for k in ka][:12],
            [etree.QName(k).localname for k in kb][:12]))
        return
    for i, (ca, cb) in enumerate(zip(ka, kb)):
        _diff(ca, cb, "%s[%d]" % (here, i), out, limit)
        if _text(ca.tail, False) != _text(cb.tail, False):
            out.append("%s[%d]: tail %r != %r" % (here, i, ca.tail, cb.tail))


def compare_packages(a, b, limit=20):
    """Returns a list of human-readable differences (empty = equivalent)."""
    out = []
    for name in a:
        if name not in b:
            out.append("%s: missing after round trip" % name)
    for name in b:
        if name not in a:
            out.append("%s: unexpected new part" % name)
    for name in a:
        if name not in b or a[name] == b[name]:
            continue
        try:
            ra = etree.fromstring(a[name], parser())
            rb = etree.fromstring(b[name], parser())
        except etree.XMLSyntaxError:
            out.append("%s: binary content differs" % name)
            continue
        found = []
        _diff(ra, rb, "", found, limit)
        out.extend("%s: %s" % (name, d) for d in found)
    return out
