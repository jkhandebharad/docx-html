"""DOCX package -> one self-contained HTML file.

Layout of the HTML:

    <main data-part="word/document.xml">          the document body, natively
      <div class="docx-section" style="...">      one per Word section; page size and
        <header data-part="word/header1.xml">     margins are its inline CSS
        <p class="Heading1" style="...">          w:p  (class = paragraph style)
          <span style="...">text</span>           w:r  (inline CSS = run properties)
        <table> <tr> <td>                         w:tbl / w:tr / w:tc
        <x-ml data-x="[...]">                     any element without a native mapping yet
    <script data-part="word/styles.xml">          every other part, verbatim
"""
import base64
import posixpath
import re

from lxml import etree

from . import styles_part
from .css import Stats, encode_bag
from .package import find_rel, main_part, rels_for
from .styles_css import BASE_CSS, lists_css, styles_css, theme_css
from .xmljson import R, W, XML_SPACE, attrs_json, jdump, parser, shell_json, to_json, w

W_P, W_R, W_T, W_TAB, W_BR = w("p"), w("r"), w("t"), w("tab"), w("br")
W_PPR, W_RPR, W_PSTYLE, W_RSTYLE = w("pPr"), w("rPr"), w("pStyle"), w("rStyle")
W_TBL, W_TR, W_TC = w("tbl"), w("tr"), w("tc")
W_TBLPR, W_TBLGRID, W_TRPR, W_TBLPREX, W_TCPR = (
    w("tblPr"), w("tblGrid"), w("trPr"), w("tblPrEx"), w("tcPr"))
W_SECTPR, W_BODY, W_HDR, W_FTR, W_HYPERLINK = (
    w("sectPr"), w("body"), w("hdr"), w("ftr"), w("hyperlink"))
W_VAL = w("val")
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
# Elements that only wrap other content become HTML wrappers with data-w="name".
INLINE_WRAP = {"hyperlink": "a", "ins": "ins", "del": "del", "moveTo": "ins",
               "moveFrom": "del", "smartTag": "span", "fldSimple": "span",
               "sdt": "span", "sdtContent": "span", "customXml": "span"}
BLOCK_WRAP = {"sdt", "sdtContent", "customXml", "footnote", "endnote", "comment"}
TEXT_LIKE = {w("delText"): "delText", w("instrText"): "instrText"}
IMAGE_TYPES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
               ".gif": "image/gif", ".bmp": "image/bmp", ".svg": "image/svg+xml"}
STYLE_ID = re.compile(r"[A-Za-z0-9_-]+")
VOID = {"br", "meta", "col", "hr", "img", "link"}
BAD_TEXT = re.compile("[\x00-\x08\x0b-\x1f\ufffe\uffff]")


class Ctx:
    def __init__(self, ns, stats, conv=None, part=None):
        self.ns = ns
        self.stats = stats
        self.conv = conv
        self.part = part

    def plain(self, el):
        return el.nsmap == self.ns


def H(parent, tag, **attrs):
    el = etree.SubElement(parent, tag)
    for key, value in attrs.items():
        el.set(key.replace("_", "-"), value)
    return el


def set_attrs(h, el):
    if el.attrib:
        h.set("data-a", jdump(attrs_json(el)))


def generic(el, out, ctx):
    x = H(out, "x-ml", data_x=jdump(to_json(el, ctx.ns)))
    ctx.stats.fallback(el)
    return x


def lead(el, tags, ctx):
    """Split children into the leading property elements and the rest."""
    kids = list(el)
    found, i = {}, 0
    for tag in tags:
        if i < len(kids) and kids[i].tag == tag:
            found[tag] = kids[i]
            i += 1
    rest = kids[i:]
    ok = (ctx.plain(el) and not any(k.tag in tags for k in rest)
          and all(ctx.plain(f) for f in found.values()))
    return found, rest, ok


def style_ref(pr, tag, ctx):
    """The leading w:pStyle / w:rStyle if it can be shown as a class."""
    if len(pr) and pr[0].tag == tag:
        s = pr[0]
        if (list(s.attrib) == [W_VAL] and STYLE_ID.fullmatch(s.get(W_VAL))
                and not len(s) and ctx.plain(s)):
            return s
    return None


def conv_blocks(el, out, ctx):
    for child in el:
        conv_block(child, out, ctx)


def conv_block(el, out, ctx, allow_sect=False):
    if el.tag == W_P:
        return conv_p(el, out, ctx, allow_sect)
    if el.tag == W_TBL:
        conv_tbl(el, out, ctx)
    elif wrap_name(el, ctx) in BLOCK_WRAP:
        div = H(out, "div", data_w=wrap_name(el, ctx))
        div.text = div.tail = "\n"
        set_attrs(div, el)
        conv_blocks(el, div, ctx)
    else:
        generic(el, out, ctx).tail = "\n"
    return None


def wrap_name(el, ctx):
    name = etree.QName(el)
    return name.localname if name.namespace == W and ctx.plain(el) else None


def conv_inline(el, out, ctx):
    if el.tag == W_R:
        conv_r(el, out, ctx)
    elif wrap_name(el, ctx) in INLINE_WRAP:
        name = wrap_name(el, ctx)
        h = H(out, INLINE_WRAP[name], data_w=name)
        set_attrs(h, el)
        for kid in el:
            conv_inline(kid, h, ctx)
    else:
        generic(el, out, ctx)


def conv_drawing(el, out, ctx):
    """A picture: exact JSON in data-x, plus a derived src and size for display."""
    blip = next(el.iter("{%s}blip" % A), None)
    rid = blip.get("{%s}embed" % R) if blip is not None else None
    name = ctx.conv.rels_of(ctx.part).get(rid) if ctx.conv and rid else None
    mime = IMAGE_TYPES.get(posixpath.splitext(name or "")[1].lower())
    if not mime or name not in ctx.conv.parts:
        return False
    img = H(out, "img", data_x=jdump(to_json(el, ctx.ns)))
    img.set("src", "data:%s;base64,%s" % (
        mime, base64.b64encode(ctx.conv.parts[name]).decode("ascii")))
    extent = next(el.iter("{%s}extent" % WP), None)
    if extent is not None and (extent.get("cx") or "").isdigit() and (extent.get("cy") or "").isdigit():
        img.set("style", "width:%.6gpt;height:%.6gpt" % (
            int(extent.get("cx")) / 12700, int(extent.get("cy")) / 12700))
    ctx.stats.fallback(el)
    return True


def conv_p(el, out, ctx, allow_sect=False):
    """Returns the w:sectPr taken out of the paragraph, if any."""
    found, rest, ok = lead(el, [W_PPR], ctx)
    if not ok:
        generic(el, out, ctx).tail = "\n"
        return None
    p = H(out, "p")
    p.tail = "\n"
    set_attrs(p, el)
    ppr, sect = found.get(W_PPR), None
    if ppr is not None:
        skip = []
        ref = style_ref(ppr, W_PSTYLE, ctx)
        if ref is not None:
            p.set("class", ref.get(W_VAL))
            skip.append(ref)
        if allow_sect and len(ppr) and ppr[-1].tag == W_SECTPR and ctx.plain(ppr[-1]):
            sect = ppr[-1]
            skip.append(sect)
        p.set("style", encode_bag(ppr, "p", ctx.stats, skip))
        num = ppr.find("%s/%s" % (w("numPr"), w("numId")))
        if num is not None and ctx.conv is not None:
            lvl = ppr.find("%s/%s" % (w("numPr"), w("ilvl")))
            key = (num.get(W_VAL) or "", (lvl.get(W_VAL) if lvl is not None else None) or "0")
            p.set("data-list", "%s-%s" % key)       # display only
            ctx.conv.lists.add(key)
    for kid in rest:
        conv_inline(kid, p, ctx)
    return sect


def add_text(h, text):
    if len(h):
        h[-1].tail = (h[-1].tail or "") + text
    else:
        h.text = (h.text or "") + text


def conv_r(el, out, ctx):
    found, rest, ok = lead(el, [W_RPR], ctx)
    if not ok:
        generic(el, out, ctx)
        return
    span = H(out, "span")
    set_attrs(span, el)
    rpr = found.get(W_RPR)
    if rpr is not None:
        skip = []
        ref = style_ref(rpr, W_RSTYLE, ctx)
        if ref is not None:
            span.set("class", ref.get(W_VAL))
            skip.append(ref)
        span.set("style", encode_bag(rpr, "r", ctx.stats, skip))
    last_bare = False
    for kid in rest:
        bare = False
        if kid.tag == W_T and not len(kid) and ctx.plain(kid):
            text = kid.text or ""
            canonical = {XML_SPACE: "preserve"} if text != text.strip() else {}
            if text and dict(kid.attrib) == canonical and not last_bare:
                add_text(span, text)
                bare = True
            else:
                t = H(span, "span", data_w="t")
                set_attrs(t, kid)
                t.text = text
        elif kid.tag == W_TAB and not kid.attrib and not len(kid) and ctx.plain(kid):
            H(span, "span", data_w="tab").text = "\t"
        elif kid.tag == W_BR and not len(kid) and ctx.plain(kid):
            set_attrs(H(span, "br"), kid)
        elif kid.tag in TEXT_LIKE and not len(kid) and ctx.plain(kid):
            t = H(span, "span", data_w=TEXT_LIKE[kid.tag])
            set_attrs(t, kid)
            t.text = kid.text or ""
        elif kid.tag == w("drawing") and conv_drawing(kid, span, ctx):
            pass
        else:
            generic(kid, span, ctx)
        last_bare = bare


def conv_tbl(el, out, ctx):
    found, rest, ok = lead(el, [W_TBLPR, W_TBLGRID], ctx)
    if not ok:
        generic(el, out, ctx).tail = "\n"
        return
    table = H(out, "table")
    table.text = table.tail = "\n"
    set_attrs(table, el)
    if W_TBLPR in found:
        ref = style_ref(found[W_TBLPR], w("tblStyle"), ctx)
        if ref is not None:
            table.set("class", ref.get(W_VAL))
        table.set("style", encode_bag(found[W_TBLPR], "tbl", ctx.stats,
                                      [ref] if ref is not None else ()))
    if W_TBLGRID in found:
        table.set("data-w-grid", jdump(to_json(found[W_TBLGRID], ctx.ns)))
        ctx.stats.fallback(found[W_TBLGRID])
    for kid in rest:
        if kid.tag == W_TR:
            conv_tr(kid, table, ctx)
        else:
            generic(kid, table, ctx).tail = "\n"


def conv_tr(el, out, ctx):
    found, rest, ok = lead(el, [W_TBLPREX, W_TRPR], ctx)
    if not ok:
        generic(el, out, ctx).tail = "\n"
        return
    tr = H(out, "tr")
    tr.text = tr.tail = "\n"
    set_attrs(tr, el)
    if W_TBLPREX in found:
        tr.set("data-w-prex", jdump(to_json(found[W_TBLPREX], ctx.ns)))
        ctx.stats.fallback(found[W_TBLPREX])
    if W_TRPR in found:
        tr.set("style", encode_bag(found[W_TRPR], "tr", ctx.stats))
    for kid in rest:
        if kid.tag == W_TC:
            conv_tc(kid, tr, ctx)
        else:
            generic(kid, tr, ctx).tail = "\n"


def conv_tc(el, out, ctx):
    found, rest, ok = lead(el, [W_TCPR], ctx)
    if not ok:
        generic(el, out, ctx).tail = "\n"
        return
    td = H(out, "td")
    td.text = td.tail = "\n"
    set_attrs(td, el)
    tcpr = found.get(W_TCPR)
    if tcpr is not None:
        td.set("style", encode_bag(tcpr, "tc", ctx.stats))
        span = tcpr.find(w("gridSpan"))
        if span is not None and (span.get(W_VAL) or "").isdigit():
            td.set("colspan", span.get(W_VAL))      # display only
    for kid in rest:
        conv_block(kid, td, ctx)


class _Converter:
    def __init__(self, parts):
        self.parts = parts
        self.stats = Stats()
        self.native = set()         # part names converted natively
        self.rels = {}
        self.lists = set()          # (numId, ilvl) used directly on paragraphs
        self._rels = {}

    def rels_of(self, part):
        if part not in self._rels:
            self._rels[part] = {rid: t for rid, _type, t in rels_for(self.parts, part)}
        return self._rels[part]

    def native_part(self, name, tag, root_tags):
        """A part whose root holds block content (header, footer, notes, comments)."""
        if name in self.native or name not in self.parts:
            return None
        try:
            root = etree.fromstring(self.parts[name], parser())
        except etree.XMLSyntaxError:
            return None
        if root.tag not in root_tags:
            return None
        el = etree.Element(tag)
        el.set("id", posixpath.splitext(posixpath.basename(name))[0])
        el.set("data-part", name)
        el.set("data-w-root", jdump(shell_json(root)))
        el.text = el.tail = "\n"
        conv_blocks(root, el, Ctx(root.nsmap, self.stats, self, name))
        self.native.add(name)
        self.stats.total += sum(1 for _ in root.iter())
        return el

    def new_section(self, main, n):
        div = H(main, "div", id="section-%d" % n)
        div.set("class", "docx-section")
        div.text = div.tail = "\n"
        return div

    def close_section(self, div, sect, mode, ctx):
        div.set("data-w-sect", mode)
        if sect is None:
            return
        div.set("style", encode_bag(sect, "sect", ctx.stats))
        headers = 0
        for ref in sect:
            if ref.tag not in (w("headerReference"), w("footerReference")):
                continue
            name = self.rels.get(ref.get("{%s}id" % R))
            is_header = ref.tag == w("headerReference")
            el = self.native_part(name, "header" if is_header else "footer",
                                  (W_HDR,) if is_header else (W_FTR,)) if name else None
            if el is None:
                continue
            el.set("data-w-type", ref.get(w("type")) or "")
            if is_header:
                div.insert(headers, el)
                headers += 1
            else:
                div.append(el)

    def document(self, html_body, name):
        try:
            root = etree.fromstring(self.parts[name], parser())
        except etree.XMLSyntaxError:
            return
        body = root.find(W_BODY)
        if body is None or body.attrib or body.nsmap != root.nsmap:
            return
        self.rels = {rid: target for rid, _type, target in rels_for(self.parts, name)}
        ctx = Ctx(root.nsmap, self.stats, self, name)
        main = H(html_body, "main", data_part=name,
                 data_w_root=jdump(to_json(root, None, hole=lambda c: c is body)))
        main.set("class", "docx-document")
        main.text = main.tail = "\n"
        kids = list(body)
        n = 1
        div = self.new_section(main, n)
        closed = False
        for i, kid in enumerate(kids):
            if kid.tag == W_SECTPR and i == len(kids) - 1 and ctx.plain(kid):
                self.close_section(div, kid, "body", ctx)
                closed = True
                break
            sect = conv_block(kid, div, ctx, allow_sect=True)
            if sect is not None:
                self.close_section(div, sect, "p", ctx)
                n += 1
                div = self.new_section(main, n)
        if not closed:
            self.close_section(div, None, "none", ctx)
        self.native.add(name)
        self.stats.total += sum(1 for _ in root.iter())
        for suffix, root_tag in (("/footnotes", "footnotes"), ("/endnotes", "endnotes"),
                                 ("/comments", "comments")):
            el = self.native_part(find_rel(self.parts, name, suffix), "section", (w(root_tag),))
            if el is not None:
                el.set("class", "docx-notes")
                html_body.append(el)
        styles = find_rel(self.parts, name, "/styles")
        encoded = styles_part.encode(self.parts[styles], self.stats) if styles else None
        if encoded:
            el = H(html_body, "style", type="text/x-docx-styles", data_part=styles,
                   data_w_root=jdump(encoded[0]))
            el.text = etree.CDATA("\n" + encoded[1])
            el.tail = "\n"
            self.native.add(styles)

    def embed(self, html_body):
        manifest = H(html_body, "script", type="application/json", id="docx-manifest")
        manifest.text = etree.CDATA(jdump({"version": 1, "order": list(self.parts)}))
        manifest.tail = "\n"
        for name, data in self.parts.items():
            if name in self.native:
                continue
            text = None
            if name.endswith((".xml", ".rels")):
                try:
                    text = data.decode("utf-8")
                except UnicodeDecodeError:
                    text = None
                if text is not None and ("\r" in text or "]]>" in text or BAD_TEXT.search(text)):
                    text = None
            if text is not None:
                s = H(html_body, "script", type="application/xml", data_part=name)
                s.text = etree.CDATA(text)
            else:
                s = H(html_body, "script", type="application/octet-stream",
                      data_part=name, data_encoding="base64")
                s.text = base64.b64encode(data).decode("ascii")
            s.tail = "\n"


def docx_to_html(parts):
    """parts: {name: bytes} from read_docx. Returns (html text, Stats)."""
    conv = _Converter(parts)
    doc = main_part(parts)
    html = etree.Element("html")
    html.set("data-docx-html", "1")
    head = H(html, "head")
    H(head, "meta", charset="utf-8")
    H(head, "title").text = "docx-html"
    body = H(html, "body")
    body.text = "\n"
    if doc in parts:
        conv.document(body, doc)
    for kind, css in (("base", BASE_CSS), ("theme", theme_css(parts, doc)),
                      ("styles", styles_css(parts, doc)),
                      ("lists", lists_css(parts, doc, conv.lists))):
        H(head, "style", data_derived=kind).text = "\n" + css.strip() + "\n"
    conv.embed(body)
    for el in html.iter():
        if not len(el) and el.text is None and el.tag not in VOID:
            el.text = ""
    text = "<!DOCTYPE html>\n" + etree.tostring(html, encoding="unicode", method="xml")
    return text, conv.stats
