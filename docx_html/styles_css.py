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
td{vertical-align:top;border-top:var(--w-border-insideH,none);border-left:var(--w-border-insideV,none);padding:var(--w-cell-padding-top,0) var(--w-cell-padding-right,5.4pt) var(--w-cell-padding-bottom,0) var(--w-cell-padding-left,5.4pt)}
.docx-textbox{border:1px dashed #999;margin:4pt 0;padding:4pt}
.docx-object{outline:1px dashed #999}
img{vertical-align:bottom}
ins{text-decoration:underline;color:#1a7f37}
del{color:#b42318}
.docx-notes{background:#fff;margin:0 auto 24px;padding:24px;max-width:612pt;box-sizing:border-box;font-size:.9em}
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
           if not k.startswith("--") or k.startswith("--w-border-")]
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

    def table_decls(style_id, seen=()):
        style = styles.get(style_id)
        if style is None or style_id in seen:
            return []
        based = style.find(w("basedOn"))
        decls = table_decls(based.get(w("val")), seen + (style_id,)) if based is not None else []
        return decls + _native(style.find(w("tblPr")), "tbl")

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
        elif kind == "table":
            out += _rule('table[class~="%s"]' % style_id, table_decls(style_id))
    return out + style_lists(parts, doc_part, styles)


def style_lists(parts, doc_part, styles):
    """Bullets and numbers for paragraph styles that carry w:numPr."""
    out = ""
    for style_id, style in styles.items():
        if style.get(w("type")) != "paragraph" or not STYLE_ID.fullmatch(style_id):
            continue
        current, seen = style, set()
        while current is not None and id(current) not in seen:
            seen.add(id(current))
            num = current.find("%s/%s/%s" % (w("pPr"), w("numPr"), w("numId")))
            if num is not None:
                lvl = current.find("%s/%s/%s" % (w("pPr"), w("numPr"), w("ilvl")))
                key = (num.get(w("val")) or "", (lvl.get(w("val")) if lvl is not None else None) or "0")
                out += _list_rule(parts, doc_part, '.docx-section p[class~="%s"]' % style_id,
                                  key, indent=False)
                break
            based = current.find(w("basedOn"))
            current = styles.get(based.get(w("val"))) if based is not None else None
    return out


BULLETS = {"\uf0b7": "\u2022", "\uf0a7": "\u25aa", "\uf0d8": "\u27a2", "\uf0fc": "\u2713"}
NUM_FORMATS = {"decimal": "decimal", "lowerLetter": "lower-alpha", "upperLetter": "upper-alpha",
               "lowerRoman": "lower-roman", "upperRoman": "upper-roman"}


def _css_string(text):
    return '"%s"' % re.sub(r'[\\"<>&\n]', "", text)


def _list_rule(parts, doc_part, selector, key, indent=True):
    root = _parse(parts, find_rel(parts, doc_part, "/numbering"))
    if root is None:
        return ""
    num_id, ilvl = key
    num = next((n for n in root.iter(w("num")) if n.get(w("numId")) == num_id), None)
    ref = num.find(w("abstractNumId")) if num is not None else None
    abstract = next((a for a in root.iter(w("abstractNum"))
                     if ref is not None and a.get(w("abstractNumId")) == ref.get(w("val"))), None)
    lvl = next((l for l in abstract.iter(w("lvl")) if l.get(w("ilvl")) == ilvl), None) \
        if abstract is not None else None
    if lvl is None:
        return ""
    fmt = lvl.find(w("numFmt"))
    fmt = fmt.get(w("val")) if fmt is not None else "decimal"
    text = lvl.find(w("lvlText"))
    text = (text.get(w("val")) or "") if text is not None else ""
    decls = _native(lvl.find(w("pPr")), "p") if indent else []
    if fmt == "bullet":
        mark = "".join(BULLETS.get(c, "\u2022" if "\ue000" <= c <= "\uf8ff" else c) for c in text)
        content = _css_string(mark + "  ")
    else:
        counter = "list-%s-%s" % (num_id, ilvl)
        decls.append(("counter-increment", counter))
        pieces = []
        for bit in re.split(r"(%\d)", text):
            if re.fullmatch(r"%\d", bit):
                pieces.append("counter(list-%s-%d,%s)" % (
                    num_id, int(bit[1]) - 1, NUM_FORMATS.get(fmt, "decimal")))
            elif bit:
                pieces.append(_css_string(bit))
        content = " ".join(pieces + ['"  "'])
    return _rule(selector, decls) + "%s::before{content:%s}\n" % (selector, content)


def lists_css(parts, doc_part, used):
    """Rules for paragraphs that set numbering directly (data-list="numId-ilvl")."""
    return "".join(_list_rule(parts, doc_part, '.docx-section p[data-list="%s-%s"]' % key, key)
                   for key in sorted(used))
