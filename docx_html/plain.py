"""Plain HTML mode: HTML and CSS only, for people and language models to edit.

    docx_to_plain_html(parts)                 -> (html, notes)
    plain_html_to_docx(html, template_parts)  -> (parts, warnings)

The plain HTML holds the body of the document and nothing else: no JSON, no
ids, no embedded parts. Going back to Word needs a template .docx; the header,
footer, page setup, styles, theme and numbering are taken from it unchanged
and only the body is rebuilt from the HTML.

Unlike the lossless mode this is not an exact copy. Tracked changes are
accepted, content controls and fields are flattened to their text, and
anything with no plain form (footnote marks, shapes ...) is left out and
reported.
"""
import base64
import json
import posixpath
import re
import struct
from collections import Counter
from copy import deepcopy

from lxml import etree

from .css import CODECS, COMPLEX_OWNER, OWNER, Toggle, parse_style, sort_ppr
from .package import find_rel, main_part
from .to_docx import Ctx, dec_blocks, local, parse_html
from .to_html import docx_to_html
from .xmljson import R, W, jdump, parser, scope_of, split, to_json, w

W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
W_P, W_R, W_PPR, W_RPR, W_VAL = w("p"), w("r"), w("pPr"), w("rPr"), w("val")


def _serialize(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rels_name(part):
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


# ============================================================ Word -> plain HTML

UNWRAP = {"ins", "moveTo", "smartTag", "customXml", "fldSimple"}
REMOVE = {"del", "moveFrom", "proofErr", "bookmarkStart", "bookmarkEnd",
          "lastRenderedPageBreak", "commentRangeStart", "commentRangeEnd",
          "commentReference", "fldChar", "instrText", "permStart", "permEnd",
          "noProof", "lang", "szCs", "bCs", "iCs", "tblLook", "cnfStyle",
          "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
          "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange",
          "tcPrChange", "tblGridChange", "numberingChange"}
THEME_ATTRS = {"themeColor", "themeTint", "themeShade", "themeFill", "themeFillTint",
               "themeFillShade"}
QUIET_JSON = {"--w-numPr", "--w-rPr", "--w-@"}


def _unwrap_xml(el, children):
    parent = el.getparent()
    at = parent.index(el)
    for child in children:
        parent.insert(at, child)
        at += 1
    parent.remove(el)


def _simplify(root):
    """Reduce document.xml to what plain HTML can carry."""
    for el in list(root.iter()):
        parent = el.getparent()
        if parent is None or not isinstance(el.tag, str):
            continue
        uri, name = split(el.tag)
        if uri == W and name in REMOVE:
            parent.remove(el)
            continue
        if uri == W and name in UNWRAP:
            _unwrap_xml(el, list(el))
            continue
        if uri == W and name == "sdt":
            content = el.find(w("sdtContent"))
            _unwrap_xml(el, list(content) if content is not None else [])
            continue
        for key in list(el.attrib):
            attr_uri, attr = split(key)
            if ((attr_uri == W and (attr.startswith("rsid") or attr in THEME_ATTRS))
                    or (attr_uri == W14 and attr in ("paraId", "textId"))):
                del el.attrib[key]
        if uri == W and name == "rFonts":
            if el.get(w("ascii")) is None and el.get(w("hAnsi")) is not None:
                el.set(w("ascii"), el.get(w("hAnsi")))
            for key in list(el.attrib):
                if key not in (w("ascii"), w("asciiTheme")):
                    del el.attrib[key]
            if not el.attrib:
                parent.remove(el)
    for r in list(root.iter(W_R)):
        if all(c.tag == W_RPR for c in r) and r.getparent() is not None:
            r.getparent().remove(r)
    # The paragraph mark's formatting only matters for an empty paragraph;
    # show it there as an empty run, and rebuild it from the first run later.
    for p in root.iter(W_P):
        ppr = p.find(W_PPR)
        mark = ppr.find(W_RPR) if ppr is not None else None
        if mark is None:
            continue
        ppr.remove(mark)
        if len(mark) and next(p.iter(W_R), None) is None:
            etree.SubElement(p, W_R).append(mark)


def _push(parent, after, text):
    if not text:
        return
    if after is None:
        parent.text = (parent.text or "") + text
    else:
        after.tail = (after.tail or "") + text


def _unwrap_html(el, keep_children=True):
    parent = el.getparent()
    at = parent.index(el)
    last = parent[at - 1] if at else None
    if keep_children:
        _push(parent, last, el.text)
        for child in list(el):
            parent.insert(at, child)
            at += 1
            last = child
    _push(parent, last, el.tail)
    parent.remove(el)


def _targets(parts, part):
    out = {}
    name = _rels_name(part)
    if name in parts:
        for rel in etree.fromstring(parts[name]):
            if isinstance(rel.tag, str):
                out[rel.get("Id")] = rel.get("Target", "")
    return out


def docx_to_plain_html(parts):
    """Returns (html text, notes about content that was left out)."""
    parts = dict(parts)
    doc = main_part(parts)
    root = etree.fromstring(parts[doc], parser())
    _simplify(root)
    parts[doc] = _serialize(root)
    text, _stats = docx_to_html(parts)
    html = etree.fromstring(text.encode("utf-8"))
    targets = _targets(parts, doc)
    left_out = Counter()

    for el in list(html.iter()):
        if el.getparent() is None:
            continue
        classes = (el.get("class") or "").split()
        if (el.tag in ("script", "header", "footer")
                or (el.tag == "style" and el.get("type"))
                or (el.tag == "section" and "docx-notes" in classes)):
            _unwrap_html(el, keep_children=False)

    for el in list(html.iter()):
        kind = el.get("data-w")
        if el.tag == "x-ml":
            left_out[json.loads(el.get("data-x"))[0]] += 1
            _unwrap_html(el, keep_children=False)
            continue
        if kind == "tab":
            el.attrib.clear()
            el.set("class", "docx-tab")
            continue
        if kind == "hyperlink":
            attrs = json.loads(el.get("data-a") or "{}")
            rid = next((v for k, v in attrs.items() if k.endswith(":id")), None)
            anchor = next((v for k, v in attrs.items() if k.endswith(":anchor")), None)
            href = targets.get(rid) or ("#" + anchor if anchor else None)
            if href:
                el.attrib.clear()
                el.set("href", href)
            else:
                _unwrap_html(el)
            continue
        if kind:
            _unwrap_html(el)
            continue
        if el.tag == "br":
            page = '"page"' in (el.get("data-a") or "")
            el.attrib.clear()
            if page:
                el.set("class", "page-break")
            continue
        for name in list(el.attrib):
            if name.startswith("data-") and name != "data-list":
                del el.attrib[name]
        if el.get("style") is not None:
            section = "docx-section" in (el.get("class") or "").split()
            keep = []
            for name, value in parse_style(el.get("style")):
                if value[:1] in ("[", "{"):
                    if not section and name not in QUIET_JSON:
                        left_out[name[2:].replace("-", ":", 1)] += 1
                elif not (section and name.startswith("--")):
                    keep.append("%s:%s" % (name, value))
            if keep:
                el.set("style", ";".join(keep))
            else:
                del el.attrib["style"]

    for el in html.iter():
        if not len(el) and el.text is None and el.tag not in ("br", "meta", "img"):
            el.text = ""
    html.find("head/title").text = "Document"
    out = "<!DOCTYPE html>\n" + etree.tostring(html, encoding="unicode", method="html")
    notes = ["left out %d x %s (no plain HTML form yet)" % (n, tag)
             for tag, n in left_out.most_common()]
    return out, notes


# ============================================================ plain HTML -> Word

NEWLINES = re.compile(r"[ \t]*[\r\n][ \t\r\n]*")
MARK = "\ue000"       # stands for whitespace that came from a line break in the HTML source
LENGTH = re.compile(r"(-?\d*\.?\d+)\s*(pt|px|in|cm|mm|pc)?")
FACTOR = {"pt": 1, "px": 0.75, "in": 72, "cm": 28.3465, "mm": 2.83465, "pc": 12}
LENGTH_PROPS = {"font-size", "margin-top", "margin-right", "margin-bottom", "margin-left",
                "text-indent", "width", "min-height", "padding-top", "padding-right",
                "padding-bottom", "padding-left"}
COLORS = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
          "blue": "0000FF", "gray": "808080", "grey": "808080", "yellow": "FFFF00",
          "orange": "FFA500", "purple": "800080", "navy": "000080", "teal": "008080",
          "maroon": "800000", "silver": "C0C0C0", "lime": "00FF00", "aqua": "00FFFF",
          "fuchsia": "FF00FF", "olive": "808000"}
SIDES = ("top", "right", "bottom", "left")
BLOCK = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "table", "div", "section", "article",
         "ul", "ol", "li", "blockquote", "main", "body", "html", "pre", "figure", "aside",
         "nav"}
SKIP = {"script", "style", "head", "title", "meta", "link", "header", "footer", "hr", "x-ml"}
IMPLIED = {"b": [("font-weight", "bold")], "strong": [("font-weight", "bold")],
           "i": [("font-style", "italic")], "em": [("font-style", "italic")],
           "u": [("text-decoration", "underline")],
           "sup": [("vertical-align", "super")], "sub": [("vertical-align", "sub")]}
NO_VALUE = {"none", "normal", "auto", "inherit", "initial", "unset"}
IMAGE_EXT = {"image/png": ".png", "image/jpeg": ".jpg", "image/gif": ".gif",
             "image/bmp": ".bmp"}
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
             "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
             "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
             "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
             "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
              "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
               "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
               "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
               "tblDescription"]
DRAWING = (
    '<w:drawing xmlns:w="%s" xmlns:r="%s"'
    ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
    '<wp:docPr id="{n}" name="Picture {n}"/><a:graphic><a:graphicData'
    ' uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr>'
    '<pic:cNvPr id="{n}" name="Picture {n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>'
    '<a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>'
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>'
    '</a:graphic></wp:inline></w:drawing>') % (W, R)


def _length(value):
    m = LENGTH.fullmatch(value.strip().lower())
    if not m or (m.group(2) is None and float(m.group(1)) != 0):
        return None
    return "%.10gpt" % round(float(m.group(1)) * FACTOR[m.group(2) or "pt"], 2)


def _color(value):
    v = value.strip().lower()
    if v in COLORS:
        return "#" + COLORS[v]
    if re.fullmatch(r"#[0-9a-f]{3}", v):
        return "#" + "".join(c * 2 for c in v[1:]).upper()
    if re.fullmatch(r"#[0-9a-f]{6}", v):
        return v.upper()
    m = re.fullmatch(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", v)
    if m and all(int(g) < 256 for g in m.groups()):
        return "#%02X%02X%02X" % tuple(int(g) for g in m.groups())
    return None


def _border(value):
    width = line = color = None
    for token in re.sub(r"\(\s*([^)]*?)\s*\)", lambda m: "(" + m.group(1).replace(" ", "") + ")",
                        value).split():
        if token.lower() in ("solid", "double", "dashed", "dotted"):
            line = token.lower()
        elif _length(token) and not token.startswith("-"):
            width = _length(token)
        elif _color(token):
            color = _color(token)
    if line is None or width in ("0pt",):
        return None
    return "%s %s%s" % (width or "0.5pt", line, " " + color if color else "")


def _weight(value):
    return "bold" if value in ("bold", "bolder") or (value.isdigit() and int(value) >= 600) \
        else "normal"


TOGGLES = {
    "font-weight": _weight,
    "font-style": lambda v: "italic" if v in ("italic", "oblique") else "normal",
    "text-transform": lambda v: "uppercase" if v == "uppercase" else "none",
}


def _candidates(name, value):
    if name in LENGTH_PROPS:
        return [v for v in [_length(value)] if v]
    if name in ("color", "background-color"):
        return [v for v in [_color(value), value.lower()] if v]
    if name == "text-decoration":
        return ["underline"] if "underline" in value else []
    if name == "line-height" and value.endswith("%"):
        try:
            return ["%.10g" % (float(value[:-1]) / 100)]
        except ValueError:
            return []
    return [value]


def _nodes(el):
    if el.text:
        yield el.text
    for child in el:
        yield child
        if child.tail:
            yield child.tail


def _sort(el, order):
    keys, last = [], -1
    for child in el:
        uri, name = split(child.tag)
        if uri == W and name in order:
            last = order.index(name)
        keys.append(last)
    if keys != sorted(keys):
        for _k, _i, child in sorted(zip(keys, range(len(keys)), list(el)),
                                    key=lambda t: t[:2]):
            el.append(child)


def _image_size(data):
    """(width, height) in pixels for PNG, GIF and JPEG, else None."""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        return struct.unpack(">II", data[16:24])
    if data[:4] in (b"GIF8",) and len(data) >= 10:
        return struct.unpack("<HH", data[6:10])
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker == 0xFF:
                i += 1
            elif 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
                height, width = struct.unpack(">HH", data[i + 5:i + 9])
                return width, height
            elif marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
            else:
                i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    return None


class _Rels:
    def __init__(self, parts, part):
        self.name = _rels_name(part)
        if self.name in parts:
            self.root = etree.fromstring(parts[self.name])
        else:
            self.root = etree.Element("{%s}Relationships" % RELS, nsmap={None: RELS})
        self.added = {}

    def add(self, kind, target, external=False):
        key = (kind, target, external)
        if key not in self.added:
            used = {rel.get("Id") for rel in self.root}
            n = 1
            while "rIdP%d" % n in used:
                n += 1
            rel = etree.SubElement(self.root, "{%s}Relationship" % RELS)
            rel.set("Id", "rIdP%d" % n)
            rel.set("Type", OFFICE_REL + kind)
            rel.set("Target", target)
            if external:
                rel.set("TargetMode", "External")
            self.added[key] = "rIdP%d" % n
        return self.added[key]

    def save(self, parts):
        if self.added:
            parts[self.name] = _serialize(self.root)


class _Builder:
    """Turns free-form HTML into the strict p / span / table shape to_docx decodes."""

    def __init__(self, parts, doc, scope, warn):
        self.parts, self.doc, self.warn = parts, doc, warn
        self.pw = self._prefix(scope, W, "w")
        self.pr = self._prefix(scope, R, "r")
        self.rels = _Rels(parts, doc)
        self.styles = self._style_ids()
        self.list_ids, self.list_for = self._numbering()
        self.images = 0
        self.cur = None
        self.holders = []

    @staticmethod
    def _prefix(scope, uri, default):
        found = next((p for p, u in scope.items() if u == uri and p), None)
        if found is None:
            scope[default] = uri
            found = default
        return found

    def _style_ids(self):
        name = find_rel(self.parts, self.doc, "/styles")
        if not name:
            return None
        root = etree.fromstring(self.parts[name], parser())
        return {s.get(w("styleId")) for s in root.iter(w("style"))}

    def _numbering(self):
        name = find_rel(self.parts, self.doc, "/numbering")
        if not name:
            return set(), {}
        root = etree.fromstring(self.parts[name], parser())
        formats = {}
        for abstract in root.iter(w("abstractNum")):
            fmt = abstract.find("%s/%s" % (w("lvl"), w("numFmt")))
            formats[abstract.get(w("abstractNumId"))] = fmt.get(W_VAL) if fmt is not None else ""
        ids, first = set(), {}
        for num in root.iter(w("num")):
            ref = num.find(w("abstractNumId"))
            fmt = formats.get(ref.get(W_VAL) if ref is not None else None, "")
            ids.add(num.get(w("numId")))
            first.setdefault("ul" if fmt == "bullet" else "ol", num.get(w("numId")) + "-0")
        return ids, first

    def note(self, message):
        if message not in self.warn:
            self.warn.append(message)

    def known(self, style):
        if style and (self.styles is None or style in self.styles):
            return True
        if style:
            self.note("style \"%s\" is not in the template; used the default look" % style)
        return False

    # ---- CSS

    def decls(self, style, kind):
        """(declarations for this element, declarations inherited by its runs)."""
        items = []
        for name, value in parse_style(style):
            name = name if name.startswith("--") else name.lower()
            value = re.sub(r"\s*!important\s*$", "", value)
            bits = value.split()
            if name == "margin" and 1 <= len(bits) <= 4:
                picks = {1: (0, 0, 0, 0), 2: (0, 1, 0, 1), 3: (0, 1, 2, 1), 4: (0, 1, 2, 3)}
                items += [("margin-" + s, bits[i]) for s, i in zip(SIDES, picks[len(bits)])]
            elif name == "border":
                items += [("border-" + s, value) for s in ("top", "left", "bottom", "right")]
            else:
                items.append((name, value))
        own, runs = [], []
        kinds = (kind, "r") if kind == "p" else (kind,)
        for name, value in items:
            if name.startswith("--"):
                if name in COMPLEX_OWNER[kind] or value[:1] not in ("[", "{"):
                    own.append((name, value))
                else:
                    self.note("ignored %s: raw document data is not read from plain HTML" % name)
                continue
            if name in COMPLEX_OWNER[kind]:
                border = _border(value)
                if border:
                    own.append((name, border))
                continue
            k = next((k for k in kinds if name in OWNER[k]), None)
            if k is None:
                self.note("CSS property %s is not supported here and was ignored" % name)
                continue
            codec = CODECS[k][OWNER[k][name]]
            if isinstance(codec, Toggle):
                fitted = TOGGLES[name](value.lower())
            else:
                fitted = next((c for c in _candidates(name, value) if codec.dec({name: c})), None)
            if fitted is None:
                if value.lower() not in NO_VALUE:
                    self.note("could not use %s:%s" % (name, value))
                continue
            (own if k == kind else runs).append((name, fitted))
        return own, runs

    @staticmethod
    def _style(decls):
        merged = {}
        for name, value in decls:
            merged.pop(name, None)
            merged[name] = value
        return ";".join("%s:%s" % d for d in merged.items())

    # ---- blocks

    def blocks(self, src, dst):
        pending = []

        def flush():
            if any(not isinstance(n, str) or n.strip() for n in pending):
                self.start_paragraph()
                p = etree.SubElement(dst, "p")
                self.inline(pending, p, [], None, None)
                self.end_paragraph()
            pending.clear()

        for node in _nodes(src):
            tag = "" if isinstance(node, str) else local(node)
            if isinstance(node, str) or (tag and tag not in BLOCK and tag not in SKIP):
                pending.append(node)
                continue
            if not tag or tag in SKIP:
                continue
            flush()
            if tag == "table":
                self.table(node, dst)
            elif tag in ("ul", "ol"):
                for item in node:
                    if local(item) == "li":
                        self.paragraph(item, dst, self.list_for.get(tag))
                    elif local(item):
                        self.blocks(item, dst)
            elif tag == "p" or re.fullmatch(r"h[1-6]", tag) or tag == "li":
                self.paragraph(node, dst)
            else:
                self.blocks(node, dst)
        flush()

    def paragraph(self, node, dst, list_key=None):
        tag = local(node)
        p = etree.SubElement(dst, "p")
        own, runs = self.decls(node.get("style"), "p")
        style = next(iter((node.get("class") or "").split()), None)
        if style is None and tag.startswith("h"):
            style = "Heading" + tag[1]
            if self.styles is not None and style not in self.styles:
                style, runs = None, [("font-weight", "bold")] + runs
        if style is None and tag == "li" and self.styles and "ListParagraph" in self.styles:
            style = "ListParagraph"
        if self.known(style):
            p.set("class", style)
        key = node.get("data-list") or list_key
        if key:
            m = re.fullmatch(r"(\d+)-(\d+)", key)
            if m and m.group(1) in self.list_ids:
                own.insert(0, ("--w-numPr", jdump(
                    [self.pw + ":numPr", {},
                     [self.pw + ":ilvl", {self.pw + ":val": m.group(2)}],
                     [self.pw + ":numId", {self.pw + ":val": m.group(1)}]])))
            else:
                self.note("list \"%s\" is not in the template; made a plain paragraph" % key)
        if own:
            p.set("style", self._style(own))
        self.start_paragraph()
        self.inline(_nodes(node), p, runs, None, None)
        self.end_paragraph()

    def table(self, node, dst):
        table = etree.SubElement(dst, "table")
        style = next(iter((node.get("class") or "").split()), None)
        if self.known(style):
            table.set("class", style)
        own, _runs = self.decls(node.get("style"), "tbl")
        if own:
            table.set("style", self._style(own))

        def rows(container):
            for child in container:
                tag = local(child)
                if tag in ("thead", "tbody", "tfoot"):
                    rows(child)
                elif tag == "tr":
                    self.row(child, table)

        rows(node)

    def row(self, node, table):
        tr = etree.SubElement(table, "tr")
        own, _runs = self.decls(node.get("style"), "tr")
        if own:
            tr.set("style", self._style(own))
        for cell in node:
            if local(cell) not in ("td", "th"):
                continue
            td = etree.SubElement(tr, "td")
            own, _runs = self.decls(cell.get("style"), "tc")
            span = cell.get("colspan") or ""
            if span.isdigit() and int(span) > 1 and not any(n == "--w-gridSpan-val" for n, _v in own):
                own.append(("--%s-gridSpan-val" % self.pw, span))
            if own:
                td.set("style", self._style(own))
            self.blocks(cell, td)

    # ---- inline content, flattened into runs

    def start_paragraph(self):
        self.cur, self.holders = None, []

    def end_paragraph(self):
        if self.holders:
            obj, attr = self.holders[-1]
            setattr(obj, attr, getattr(obj, attr).rstrip(MARK))
        for obj, attr in self.holders:
            setattr(obj, attr, getattr(obj, attr).replace(MARK, " "))
        self.cur, self.holders = None, []

    def run(self, target, key, decls, style):
        if self.cur is None or self.cur[0] is not target or self.cur[1] != key:
            span = etree.SubElement(target, "span")
            if style:
                span.set("class", style)
            if decls:
                span.set("style", self._style(decls))
            self.cur = (target, key, span)
        return self.cur[2]

    def text(self, text, target, key, decls, style):
        text = NEWLINES.sub(MARK, text)
        if not self.holders:
            text = text.lstrip(MARK)
        if not text:
            return
        span = self.run(target, key, decls, style)
        for i, piece in enumerate(text.split("\t")):
            if i:
                etree.SubElement(span, "span").set("data-w", "tab")
            obj, attr = (span[-1], "tail") if len(span) else (span, "text")
            setattr(obj, attr, (getattr(obj, attr) or "") + piece)
            self.holders.append((obj, attr))

    def inline(self, nodes, target, decls, style, key):
        for node in nodes:
            if isinstance(node, str):
                self.text(node, target, key, decls, style)
                continue
            tag = local(node)
            if not tag or tag in ("script", "style", "x-ml"):
                continue
            classes = (node.get("class") or "").split()
            if tag == "br":
                br = etree.SubElement(self.run(target, key, decls, style), "br")
                if "page-break" in classes or "page-break" in (node.get("style") or ""):
                    br.set("data-a", jdump({self.pw + ":type": "page"}))
            elif tag == "span" and ("docx-tab" in classes or node.get("data-w") == "tab"):
                etree.SubElement(self.run(target, key, decls, style), "span").set("data-w", "tab")
            elif tag == "img":
                self.image(node, self.run(target, key, decls, style))
            elif tag == "a" and node.get("href") and local(target) == "p":
                href = node.get("href")
                wrapper = etree.SubElement(target, "a")
                wrapper.set("data-w", "hyperlink")
                if href.startswith("#"):
                    wrapper.set("data-a", jdump({self.pw + ":anchor": href[1:]}))
                else:
                    rid = self.rels.add("hyperlink", href, external=True)
                    wrapper.set("data-a", jdump({self.pr + ":id": rid}))
                link = style or ("Hyperlink" if self.styles and "Hyperlink" in self.styles else None)
                self.cur = None
                self.inline(_nodes(node), wrapper, decls, link, id(node))
                self.cur = None
            else:
                own, _runs = self.decls(node.get("style"), "r")
                named = next((c for c in classes if c != "docx-tab"), None)
                named = named if named and self.known(named) else style
                merged = decls + IMPLIED.get(tag, []) + own
                if not (node.text or len(node)) and merged:
                    self.run(target, id(node), merged, named)   # formatting of an empty line
                self.inline(_nodes(node), target, merged, named, id(node))

    def image(self, node, run):
        m = re.fullmatch(r"data:(image/[\w.+-]+);base64,(.*)", node.get("src") or "", re.S)
        ext = IMAGE_EXT.get(m.group(1).lower()) if m else None
        if not ext:
            self.note("an image was left out: only embedded PNG, JPEG, GIF or BMP images "
                      "(src=\"data:...\") can be placed in the document")
            return
        data = base64.b64decode(m.group(2))
        css = dict(parse_style(node.get("style")))
        size = []
        for prop in ("width", "height"):
            pt = _length(css.get(prop) or (node.get(prop, "") + "px" if node.get(prop) else ""))
            size.append(float(pt[:-2]) if pt else None)
        real = _image_size(data)
        real = (real[0] * 0.75, real[1] * 0.75) if real and all(real) else (300.0, 200.0)
        if size[0] is None and size[1] is None:
            size = list(real)
        elif size[0] is None:
            size[0] = size[1] * real[0] / real[1]
        elif size[1] is None:
            size[1] = size[0] * real[1] / real[0]
        self.images += 1
        name = posixpath.join(posixpath.dirname(self.doc), "media", "plain%d%s" % (self.images, ext))
        while name in self.parts:
            self.images += 1
            name = posixpath.join(posixpath.dirname(self.doc), "media",
                                  "plain%d%s" % (self.images, ext))
        self.parts[name] = data
        rid = self.rels.add("image", posixpath.relpath(name, posixpath.dirname(self.doc)))
        self._content_type(ext[1:], m.group(1).lower())
        drawing = etree.fromstring(DRAWING.format(
            cx=round(size[0] * 12700), cy=round(size[1] * 12700), n=5000 + self.images, rid=rid))
        etree.SubElement(run, "img").set("data-x", jdump(to_json(drawing)))

    def _content_type(self, ext, mime):
        root = etree.fromstring(self.parts["[Content_Types].xml"])
        ns = etree.QName(root).namespace
        if any((d.get("Extension") or "").lower() == ext for d in root.iter("{%s}Default" % ns)):
            return
        default = etree.Element("{%s}Default" % ns)
        default.set("Extension", ext)
        default.set("ContentType", mime)
        root.insert(0, default)
        self.parts["[Content_Types].xml"] = _serialize(root)


def _finish(body):
    """Fill in what Word expects but plain HTML does not spell out."""
    for rpr in list(body.iter(W_RPR)):
        fonts = rpr.find(w("rFonts"))
        if fonts is not None and fonts.get(w("ascii")):
            for attr in ("hAnsi", "cs"):
                if fonts.get(w(attr)) is None:
                    fonts.set(w(attr), fonts.get(w("ascii")))
        for src, dst in (("b", "bCs"), ("i", "iCs"), ("sz", "szCs")):
            el = rpr.find(w(src))
            if el is not None and rpr.find(w(dst)) is None:
                etree.SubElement(rpr, w(dst)).attrib.update(el.attrib)
        _sort(rpr, RPR_ORDER)
    for p in list(body.iter(W_P)):
        first = next(p.iter(W_R), None)
        rpr = first.find(W_RPR) if first is not None else None
        if rpr is not None:
            ppr = p.find(W_PPR)
            if ppr is None:
                ppr = etree.Element(W_PPR)
                p.insert(0, ppr)
            ppr.append(deepcopy(rpr))
            sort_ppr(ppr)
    for r in list(body.iter(W_R)):
        if all(c.tag == W_RPR for c in r):
            r.getparent().remove(r)
    for tbl in list(body.iter(w("tbl"))):
        pr = tbl.find(w("tblPr"))
        if pr is None:
            pr = etree.Element(w("tblPr"))
            tbl.insert(0, pr)
        if pr.find(w("tblW")) is None:
            width = etree.SubElement(pr, w("tblW"))
            width.set(w("w"), "0")
            width.set(w("type"), "auto")
        _sort(pr, TBLPR_ORDER)
        if tbl.find(w("tblGrid")) is None:
            widths = []
            for tr in tbl.findall(w("tr")):
                cols = []
                for tc in tr.findall(w("tc")):
                    span = tc.find("%s/%s" % (w("tcPr"), w("gridSpan")))
                    n = int(span.get(W_VAL)) if span is not None and (span.get(W_VAL) or "").isdigit() else 1
                    tcw = tc.find("%s/%s" % (w("tcPr"), w("tcW")))
                    size = None
                    if tcw is not None and tcw.get(w("type")) == "dxa" and (tcw.get(w("w")) or "").isdigit():
                        size = int(tcw.get(w("w"))) // max(n, 1)
                    cols += [size] * max(n, 1)
                if len(cols) > len(widths):
                    widths = cols
            grid = etree.Element(w("tblGrid"))
            for size in widths:
                etree.SubElement(grid, w("gridCol")).set(w("w"), str(size or 9360 // len(widths)))
            tbl.insert(tbl.index(pr) + 1, grid)
        for tc in tbl.iter(w("tc")):
            if tc.find(w("tcPr")) is not None:
                _sort(tc.find(w("tcPr")), TCPR_ORDER)
            if not len(tc) or tc[-1].tag != W_P:
                etree.SubElement(tc, W_P)


def plain_html_to_docx(html, template_parts):
    """Rebuild the body from plain HTML; take everything else from the template."""
    parts = dict(template_parts)
    doc = main_part(parts)
    if doc not in parts:
        raise ValueError("the template is not a Word document")
    root = etree.fromstring(parts[doc], parser())
    body = root.find(w("body"))
    if body is None:
        raise ValueError("the template has no document body")
    warn = []
    scope = scope_of(root)
    builder = _Builder(parts, doc, scope, warn)

    page = parse_html(html)
    start = next((el for el in page.iter() if local(el) == "body"), page)
    sections = [el for el in start.iter()
                if local(el) == "div" and "docx-section" in (el.get("class") or "").split()]
    sectioned = bool(sections)
    sections = sections or [start]

    setups = [deepcopy(s) for s in body.iter(w("sectPr"))]
    final, inner = (setups[-1], setups[:-1]) if setups else (None, [])
    if not sectioned and inner:         # free-form HTML: one section, set up like the first
        final, inner = inner[0], []
    for child in list(body):
        body.remove(child)
    ctx = Ctx(scope, warn)
    for i, section in enumerate(sections):
        shaped = etree.Element("div")
        builder.blocks(section, shaped)
        dec_blocks(shaped, body, ctx)
        setup = (inner[min(i, len(inner) - 1)] if inner else final) if i < len(sections) - 1 else None
        if setup is not None:
            last = body[-1] if len(body) and body[-1].tag == W_P else etree.SubElement(body, W_P)
            ppr = last.find(W_PPR)
            if ppr is None:
                ppr = etree.Element(W_PPR)
                last.insert(0, ppr)
            ppr.append(deepcopy(setup))
    _finish(body)
    if final is not None:
        body.append(final)
    builder.rels.save(parts)
    parts[doc] = _serialize(root)
    return parts, warn
