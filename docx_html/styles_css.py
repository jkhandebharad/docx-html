"""Display-only stylesheet derived from styles.xml and the theme.

The <style data-derived> blocks make the HTML look like the document in a
browser. They are regenerated on every conversion and ignored on the way
back; the source of truth for styles is still the embedded styles.xml part.
"""
import re

from lxml import etree

from .css import Stats, encode_bag, parse_style
from .package import find_rel
from .xmljson import parser, w

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
STYLE_ID = re.compile(r"[A-Za-z0-9_-]+")

BASE_CSS = """
body{background:#e8e8e8;margin:0;padding:24px 0}
.docx-section{background:#fff;margin:0 auto 24px;box-sizing:border-box;box-shadow:0 1px 4px rgba(0,0,0,.3)}
p{margin:0;white-space:pre-wrap;min-height:1em}
table{border-collapse:collapse}
td{vertical-align:top}
x-ml{display:none}
header,footer{opacity:.7}
"""


def _parse(parts, name):
    if not name:
        return None
    try:
        return etree.fromstring(parts[name], parser())
    except etree.XMLSyntaxError:
        return None


def _native(pr, kind):
    if pr is None:
        return []
    out = [(k, v) for k, v in parse_style(encode_bag(pr, kind, Stats()))
           if not k.startswith("--")]
    if kind == "r":
        fonts = pr.find(w("rFonts"))
        if fonts is not None and fonts.get(w("ascii")) is None and fonts.get(w("asciiTheme")):
            which = "major" if fonts.get(w("asciiTheme")).startswith("major") else "minor"
            out.append(("font-family", "var(--theme-font-%s)" % which))
    return out


def _rule(selector, decls):
    merged = {}
    for key, value in decls:
        merged.pop(key, None)
        merged[key] = value
    if not merged:
        return ""
    return "%s{%s}\n" % (selector, ";".join("%s:%s" % kv for kv in merged.items()))


def theme_css(parts, doc_part):
    root = _parse(parts, find_rel(parts, doc_part, "/theme"))
    if root is None:
        return ""
    decls = []
    for which in ("major", "minor"):
        latin = root.find(".//{%s}%sFont/{%s}latin" % (A, which, A))
        if latin is not None and latin.get("typeface"):
            decls.append(("--theme-font-%s" % which, '"%s"' % latin.get("typeface").replace('"', "")))
    scheme = root.find(".//{%s}clrScheme" % A)
    for slot in scheme if scheme is not None else []:
        if not isinstance(slot.tag, str) or not len(slot):
            continue
        value = slot[0].get("val") if slot[0].tag == "{%s}srgbClr" % A else slot[0].get("lastClr")
        if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
            decls.append(("--theme-color-%s" % etree.QName(slot).localname, "#" + value))
    return _rule(":root", decls)


def styles_css(parts, doc_part):
    root = _parse(parts, find_rel(parts, doc_part, "/styles"))
    if root is None:
        return ""
    defaults = (_native(root.find("%s/%s/%s" % (w("docDefaults"), w("pPrDefault"), w("pPr"))), "p")
                + _native(root.find("%s/%s/%s" % (w("docDefaults"), w("rPrDefault"), w("rPr"))), "r"))
    styles = {s.get(w("styleId")): s for s in root.iter(w("style")) if s.get(w("styleId"))}

    def resolved(style_id, seen=()):
        style = styles.get(style_id)
        if style is None or style_id in seen:
            return []
        based = style.find(w("basedOn"))
        decls = resolved(based.get(w("val")), seen + (style_id,)) if based is not None else []
        if style.get(w("type")) == "paragraph":
            decls = decls + _native(style.find(w("pPr")), "p")
        return decls + _native(style.find(w("rPr")), "r")

    out = ""
    default_decls = list(defaults)
    for style_id, style in styles.items():
        if style.get(w("type")) == "paragraph" and style.get(w("default")) in ("1", "true"):
            default_decls += resolved(style_id)
    out += _rule(".docx-section p", default_decls)
    for style_id, style in styles.items():
        if not STYLE_ID.fullmatch(style_id):
            continue
        kind = style.get(w("type"))
        if kind == "paragraph":
            out += _rule('.docx-section p[class~="%s"]' % style_id, defaults + resolved(style_id))
        elif kind == "character":
            out += _rule('.docx-section span[class~="%s"]' % style_id, resolved(style_id))
    return out
