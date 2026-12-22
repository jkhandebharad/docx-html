"""HTML produced by to_html (possibly edited) -> DOCX package."""
import base64
import html as html_lib
import json

from lxml import etree

from . import styles_part
from .css import decode_bag, sort_ppr
from .xmljson import XML_SPACE, from_json, resolve, w

W_P, W_R, W_T = w("p"), w("r"), w("t")
W_PPR, W_RPR, W_VAL = w("pPr"), w("rPr"), w("val")


class Ctx:
    def __init__(self, scope, warn):
        self.scope = scope
        self.warn = warn


def local(el):
    return etree.QName(el).localname.lower() if isinstance(el.tag, str) else ""


def parse_html(data):
    if isinstance(data, str):
        data = data.encode("utf-8")
    try:
        return etree.fromstring(data, etree.XMLParser(resolve_entities=False, huge_tree=True))
    except etree.XMLSyntaxError:
        import lxml.html
        return lxml.html.document_fromstring(data)


def apply_attrs(el, h, ctx):
    raw = h.get("data-a")
    if raw:
        for key, value in json.loads(raw).items():
            el.set(resolve(key, ctx.scope, True), value)


def props(el, h, pr_tag, style_tag, kind, ctx):
    """Build w:pPr / w:rPr / ... from the style and class attributes."""
    style = h.get("style")
    classes = (h.get("class") or "").split() if style_tag else []
    if style is None and not classes:
        return None
    pr = etree.SubElement(el, pr_tag)
    decode_bag(style, kind, pr, ctx.scope, ctx.warn)
    if classes:
        ref = etree.SubElement(pr, style_tag)
        ref.set(W_VAL, classes[0])
        pr.insert(0, ref)
    if kind == "p":
        sort_ppr(pr)
    return pr


def x_ml(h, parent, ctx):
    from_json(json.loads(h.get("data-x")), parent, ctx.scope)


def dec_blocks(h, parent, ctx):
    for child in h:
        tag = local(child)
        if tag == "p":
            dec_p(child, parent, ctx)
        elif tag == "table":
            dec_tbl(child, parent, ctx)
        elif tag == "x-ml":
            x_ml(child, parent, ctx)
        elif child.get("data-w"):
            wrapper = etree.SubElement(parent, w(child.get("data-w")))
            apply_attrs(wrapper, child, ctx)
            dec_blocks(child, wrapper, ctx)
        elif tag in ("div", "section", "article"):
            dec_blocks(child, parent, ctx)
        elif tag and tag not in ("header", "footer", "script", "style"):
            ctx.warn.append("ignored <%s> block" % tag)


def add_t(run, text):
    t = etree.SubElement(run, W_T)
    t.text = text
    if text != text.strip():
        t.set(XML_SPACE, "preserve")


def dec_inline(h, parent, ctx):
    """Paragraph-level content: runs, wrappers (hyperlink, ins, del, sdt...), raw XML."""
    def loose(text):
        if text and text.strip():
            add_t(etree.SubElement(parent, W_R), text)

    loose(h.text)
    for child in h:
        tag = local(child)
        if tag == "x-ml":
            x_ml(child, parent, ctx)
        elif child.get("data-w") and tag:
            wrapper = etree.SubElement(parent, w(child.get("data-w")))
            apply_attrs(wrapper, child, ctx)
            dec_inline(child, wrapper, ctx)
        elif tag == "span":
            dec_r(child, parent, ctx)
        elif tag:
            ctx.warn.append("ignored <%s> in paragraph" % tag)
        loose(child.tail)


def dec_p(h, parent, ctx):
    p = etree.SubElement(parent, W_P)
    apply_attrs(p, h, ctx)
    props(p, h, W_PPR, w("pStyle"), "p", ctx)
    dec_inline(h, p, ctx)
    return p


def dec_r(h, parent, ctx):
    r = etree.SubElement(parent, W_R)
    apply_attrs(r, h, ctx)
    props(r, h, W_RPR, w("rStyle"), "r", ctx)
    if h.text:
        add_t(r, h.text)
    for child in h:
        tag, kind = local(child), child.get("data-w")
        if tag == "span" and kind == "tab":
            etree.SubElement(r, w("tab"))
        elif tag == "span" and kind in ("t", "delText", "instrText"):
            t = etree.SubElement(r, w(kind))
            apply_attrs(t, child, ctx)
            t.text = child.text or None
        elif tag == "br":
            apply_attrs(etree.SubElement(r, w("br")), child, ctx)
        elif tag == "x-ml":
            x_ml(child, r, ctx)
        elif tag == "img" and child.get("data-x"):
            x_ml(child, r, ctx)
        elif tag:
            ctx.warn.append("ignored <%s> in run" % tag)
            if child.text:
                add_t(r, child.text)
        if child.tail:
            add_t(r, child.tail)


def dec_tbl(h, parent, ctx):
    tbl = etree.SubElement(parent, w("tbl"))
    apply_attrs(tbl, h, ctx)
    props(tbl, h, w("tblPr"), w("tblStyle"), "tbl", ctx)
    if h.get("data-w-grid"):
        from_json(json.loads(h.get("data-w-grid")), tbl, ctx.scope)

    def rows(container):
        for child in container:
            tag = local(child)
            if tag == "tr":
                dec_tr(child, tbl, ctx)
            elif tag == "x-ml":
                x_ml(child, tbl, ctx)
            elif tag in ("tbody", "thead", "tfoot"):
                rows(child)

    rows(h)


def dec_tr(h, parent, ctx):
    tr = etree.SubElement(parent, w("tr"))
    apply_attrs(tr, h, ctx)
    if h.get("data-w-prex"):
        from_json(json.loads(h.get("data-w-prex")), tr, ctx.scope)
    props(tr, h, w("trPr"), None, "tr", ctx)
    for child in h:
        tag = local(child)
        if tag in ("td", "th"):
            tc = etree.SubElement(tr, w("tc"))
            apply_attrs(tc, child, ctx)
            props(tc, child, w("tcPr"), None, "tc", ctx)
            dec_blocks(child, tc, ctx)
        elif tag == "x-ml":
            x_ml(child, tr, ctx)


def build_body(h_main, parent, ctx):
    body = etree.SubElement(parent, w("body"))
    for child in h_main:
        mode = child.get("data-w-sect") if isinstance(child.tag, str) else None
        if mode is None:
            dec_blocks([child], body, ctx)
            continue
        before = len(body)
        dec_blocks(child, body, ctx)
        if mode == "p":
            last = body[-1] if len(body) > before and body[-1].tag == W_P else None
            if last is None:
                last = etree.SubElement(body, W_P)
            ppr = last.find(W_PPR)
            if ppr is None:
                ppr = etree.SubElement(last, W_PPR)
                last.insert(0, ppr)
            holder = ppr
        elif mode == "body":
            holder = body
        else:
            continue
        sect = etree.SubElement(holder, w("sectPr"))
        decode_bag(child.get("style"), "sect", sect, ctx.scope, ctx.warn)
    return body


def _raw_text(script, was_xml):
    text = script.text or ""
    if not was_xml:                      # tolerant HTML parser: undo our wrappers by hand
        text = text.strip()
        if text.startswith("<![CDATA[") and text.endswith("]]>"):
            text = text[9:-3]
        elif text.startswith("&lt;"):
            text = html_lib.unescape(text)
    return text


def _serialize(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def html_to_docx(data):
    """Returns ({part name: bytes}, warnings)."""
    root = parse_html(data)
    was_xml = not hasattr(root, "text_content")
    warn = []
    parts, order = {}, []
    for el in root.iter():
        tag = local(el)
        name = el.get("data-part") if tag else None
        if tag == "script" and el.get("id") == "docx-manifest":
            order = json.loads(_raw_text(el, was_xml)).get("order", [])
        elif tag == "script" and name:
            if el.get("data-encoding") == "base64":
                parts[name] = base64.b64decode(el.text or "")
            else:
                parts[name] = _raw_text(el, was_xml).encode("utf-8")
        elif tag == "style" and name:
            shell = json.loads(el.get("data-w-root"))
            parts[name] = _serialize(styles_part.decode(shell, _raw_text(el, was_xml), warn))
        elif name and el.get("data-w-root"):
            shell = json.loads(el.get("data-w-root"))
            if tag == "main":
                def fill(parent, scope, el=el):
                    return build_body(el, parent, Ctx(scope, warn))
                part_root = from_json(shell, None, {}, fill)
            else:
                part_root = from_json(shell, None, {})
                scope = {k or "": v for k, v in part_root.nsmap.items()}
                dec_blocks(el, part_root, Ctx(scope, warn))
            parts[name] = _serialize(part_root)
    ordered = {name: parts[name] for name in order if name in parts}
    ordered.update(parts)
    return ordered, warn
