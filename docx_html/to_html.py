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

from .css import Stats, encode_bag
from .package import main_part, rels_for
from .styles_css import BASE_CSS, styles_css, theme_css
from .xmljson import R, XML_SPACE, attrs_json, jdump, parser, shell_json, to_json, w

W_P, W_R, W_T, W_TAB, W_BR = w("p"), w("r"), w("t"), w("tab"), w("br")
W_PPR, W_RPR, W_PSTYLE, W_RSTYLE = w("pPr"), w("rPr"), w("pStyle"), w("rStyle")
W_TBL, W_TR, W_TC = w("tbl"), w("tr"), w("tc")
W_TBLPR, W_TBLGRID, W_TRPR, W_TBLPREX, W_TCPR = (
    w("tblPr"), w("tblGrid"), w("trPr"), w("tblPrEx"), w("tcPr"))
W_SECTPR, W_BODY, W_HDR, W_FTR, W_HYPERLINK = (
    w("sectPr"), w("body"), w("hdr"), w("ftr"), w("hyperlink"))
W_VAL = w("val")
STYLE_ID = re.compile(r"[A-Za-z0-9_-]+")
VOID = {"br", "meta", "col", "hr", "img", "link"}
BAD_TEXT = re.compile("[\x00-\x08\x0b-\x1f\ufffe\uffff]")


class Ctx:
    def __init__(self, ns, stats):
        self.ns = ns
        self.stats = stats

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
    else:
        generic(el, out, ctx).tail = "\n"
    return None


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
    for kid in rest:
        if kid.tag == W_R:
            conv_r(kid, p, ctx)
        elif (kid.tag == W_HYPERLINK and ctx.plain(kid)
              and all(k.tag == W_R for k in kid)):
            a = H(p, "a", data_w="hyperlink")
            set_attrs(a, kid)
            for run in kid:
                conv_r(run, a, ctx)
        else:
            generic(kid, p, ctx)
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
        table.set("style", encode_bag(found[W_TBLPR], "tbl", ctx.stats))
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
            if not name or name in self.native or name not in self.parts:
                continue
            try:
                root = etree.fromstring(self.parts[name], parser())
            except etree.XMLSyntaxError:
                continue
            if root.tag not in (W_HDR, W_FTR):
                continue
            is_header = root.tag == W_HDR
            el = etree.Element("header" if is_header else "footer")
            el.set("id", posixpath.splitext(posixpath.basename(name))[0])
            el.set("data-part", name)
            el.set("data-w-type", ref.get(w("type")) or "")
            el.set("data-w-root", jdump(shell_json(root)))
            el.text = el.tail = "\n"
            conv_blocks(root, el, Ctx(root.nsmap, self.stats))
            if is_header:
                div.insert(headers, el)
                headers += 1
            else:
                div.append(el)
            self.native.add(name)
            self.stats.total += sum(1 for _ in root.iter())

    def document(self, html_body, name):
        try:
            root = etree.fromstring(self.parts[name], parser())
        except etree.XMLSyntaxError:
            return
        body = root.find(W_BODY)
        if body is None or body.attrib or body.nsmap != root.nsmap:
            return
        self.rels = {rid: target for rid, _type, target in rels_for(self.parts, name)}
        ctx = Ctx(root.nsmap, self.stats)
        main = H(html_body, "main", data_part=name,
                 data_w_root=jdump(to_json(root, None, hole=body)))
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
    for kind, css in (("base", BASE_CSS), ("theme", theme_css(parts, doc)),
                      ("styles", styles_css(parts, doc))):
        H(head, "style", data_derived=kind).text = "\n" + css.strip() + "\n"
    body = H(html, "body")
    body.text = "\n"
    if doc in parts:
        conv.document(body, doc)
    conv.embed(body)
    for el in html.iter():
        if not len(el) and el.text is None and el.tag not in VOID:
            el.text = ""
    text = "<!DOCTYPE html>\n" + etree.tostring(html, encoding="unicode", method="xml")
    return text, conv.stats
