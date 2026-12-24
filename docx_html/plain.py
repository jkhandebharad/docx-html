"""Plain HTML mode: HTML and CSS only, for people and language models to edit.

    docx_to_plain_html(parts)                 -> (html, notes)
    plain_html_to_docx(html, template_parts)  -> (parts, warnings)

The plain HTML holds the body of the document and nothing else: no JSON, no
ids, no embedded parts. Going back to Word needs a template .docx; the header,
footer, page setup, styles, theme and numbering are taken from it unchanged
and only the body is rebuilt from the HTML.

Unlike the lossless mode this is not an exact copy. Tracked changes are
accepted, content controls and fields are flattened to their text, and
anything with no plain form (footnote marks ...) is left out and reported.

Text boxes, shapes, floating pictures and equations cannot be described in
plain HTML, so they are numbered in document order and the HTML only points at
them: <div class="docx-textbox" data-object="2"> holds the editable text of a
text box, <span class="docx-object" data-object="3"> stands for anything else.
Going back, object 2 and 3 are copied from the template and the text of the
box is replaced with what the HTML says.
"""
import base64
import json
import posixpath
import re
import struct
from collections import Counter
from copy import deepcopy

from lxml import etree

from .check import docx_paragraphs, html_paragraphs, html_text_reached, missing_text
from .css import CODECS, COMPLEX_OWNER, OWNER, Toggle, parse_style, sort_ppr
from .loose import OL_TYPES, Numbering, apply_style_blocks, clean_model_output
from .package import find_rel, main_part
from .to_docx import Ctx, dec_blocks, local, parse_html
from .to_html import docx_to_html
from .xmljson import R, W, jdump, parser, scope_of, split, to_json, w

W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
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
W_T, W_TXBX = w("t"), w("txbxContent")
MARKER, BOX = w("docxObject"), "docxTextbox"
BORDER_BAGS = {"pBdr", "tblBorders", "tcBorders"}
MARGIN_BAGS = {"tcMar", "tblCellMar"}
LOGICAL = {"start": "left", "end": "right"}
BORDER_LINES = {"single": "single", "double": "double", "dashed": "dashed", "dotted": "dotted",
                "thick": "single", "dashSmallGap": "dashed", "dotDash": "dashed",
                "dotDotDash": "dashed", "triple": "double", "wave": "single"}
CHARS = {"noBreakHyphen": "\u2011", "softHyphen": "\u00ad"}
OBJECT_TAGS = {w("pict"), w("object"), w("drawing"), "{%s}AlternateContent" % MC,
               "{%s}oMath" % MATH, "{%s}oMathPara" % MATH}


def _unwrap_xml(el, children):
    parent = el.getparent()
    at = parent.index(el)
    for child in children:
        parent.insert(at, child)
        at += 1
    parent.remove(el)


def _sides(bag):
    """w:start / w:end are the same sides as w:left / w:right here."""
    for side in list(bag):
        uri, name = split(side.tag)
        if uri == W and name in LOGICAL and bag.find(w(LOGICAL[name])) is None:
            side.tag = w(LOGICAL[name])


def _plain_borders(bag, spaced):
    _sides(bag)
    for side in bag:
        uri, name = split(side.tag)
        if uri != W:
            continue
        line = side.get(W_VAL) or "none"
        size, space, color = side.get(w("sz")) or "", side.get(w("space")) or "", side.get(w("color")) or ""
        side.attrib.clear()
        if line in ("nil", "none"):
            new = {"val": "nil", "sz": "0", "space": "0", "color": "auto"}
        else:
            keep_space = spaced and name in ("top", "left", "bottom", "right") and space.isdigit()
            new = {"val": BORDER_LINES.get(line, "double" if "hick" in line else "single"),
                   "sz": size if size.isdigit() else "4",
                   "space": space if keep_space else "0",
                   "color": color.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", color) else "auto"}
        for attr, value in new.items():
            side.set(w(attr), value)


def _run_with(run, children, font=None):
    new = etree.Element(W_R)
    rpr = deepcopy(run.find(W_RPR)) if run.find(W_RPR) is not None else None
    if font:
        if rpr is None:
            rpr = etree.Element(W_RPR)
        for old in rpr.findall(w("rFonts")):
            rpr.remove(old)
        fonts = etree.Element(w("rFonts"))
        fonts.set(w("ascii"), font)
        rpr.insert(1 if len(rpr) and rpr[0].tag == w("rStyle") else 0, fonts)
    if rpr is not None:
        rpr.tail = None
        new.append(rpr)
    new.extend(children)
    return new


def _plain_text(root):
    """Special characters stored as elements become ordinary text."""
    for el in list(root.iter(w("noBreakHyphen"), w("softHyphen"), w("cr"), w("sym"), W_T)):
        run = el.getparent()
        if run is None or run.tag != W_R:
            continue
        name = split(el.tag)[1]
        if name == "t":
            pieces = (el.text or "").split("\t")
            for i, piece in enumerate(pieces[1:]):
                tab = etree.Element(w("tab"))
                rest = etree.Element(W_T)
                rest.text = piece
                at = run.index(el) + 1 + 2 * i
                run.insert(at, tab)
                run.insert(at + 1, rest)
            if len(pieces) > 1:
                el.text = pieces[0]
                for t in list(run.iter(W_T)):
                    if not t.text:
                        run.remove(t)
        elif name == "cr":
            el.tag = w("br")
        elif name in CHARS:
            el.tag = W_T
            el.attrib.clear()
            el.text = CHARS[name]
        else:
            try:
                char = chr(int(el.get(w("char")) or "", 16))
            except ValueError:
                run.remove(el)
                continue
            kids = [c for c in run if c.tag != W_RPR]
            at = kids.index(el)
            text = etree.Element(W_T)
            text.text = char
            new = [_run_with(run, kids[:at]), _run_with(run, [text], el.get(w("font"))),
                   _run_with(run, kids[at + 1:])]
            parent = run.getparent()
            where = parent.index(run)
            parent.remove(run)
            for piece in reversed(new):
                if any(c.tag != W_RPR for c in piece):
                    parent.insert(where, piece)


def _boxes(obj):
    """The text boxes of an object, outermost only. A shape is often stored
    twice (new form and fallback); each form is one group of boxes."""
    def outer(el):
        found = []
        for box in el.iter(W_TXBX):
            above = box.getparent()
            while above is not None and above is not el and above.tag != W_TXBX:
                above = above.getparent()
            if above is el or above is None:
                found.append(box)
        return found

    if obj.tag == "{%s}AlternateContent" % MC:
        groups = [outer(branch) for branch in obj if isinstance(branch.tag, str)]
        return [g for g in groups if g]
    boxes = outer(obj)
    return [boxes] if boxes else []


def _inline_picture(drawing):
    first = next((c for c in drawing if isinstance(c.tag, str)), None)
    blip = next(drawing.iter("{%s}blip" % A_NS), None)
    return (first is not None and first.tag == "{%s}inline" % WP_NS and blip is not None
            and blip.get("{%s}embed" % R) and next(drawing.iter(W_TXBX), None) is None)


def _take_objects(root):
    """Replace text boxes, shapes, floating pictures and equations with numbered
    markers; the text of a text box is lifted in front of its paragraph.
    Returns the objects in document order."""
    def is_object(el):
        parent = el.getparent()
        if not isinstance(el.tag, str) or el.tag not in OBJECT_TAGS or parent is None:
            return False
        if split(el.tag)[0] != MATH and parent.tag != W_R:
            return False
        return not (el.tag == w("drawing") and _inline_picture(el))

    found = [el for el in root.iter(*OBJECT_TAGS)
             if is_object(el) and not any(is_object(a) for a in el.iterancestors())]
    objects = []
    for n, el in enumerate(found, 1):
        objects.append(deepcopy(el))
        objects[-1].tail = None
        parent = el.getparent()
        groups = _boxes(el)
        anchor = next((a for a in el.iterancestors() if a.tag == W_P), None)
        if groups and anchor is not None and anchor.getparent() is not None:
            for box in groups[0]:
                holder = etree.Element(w("customXml"))
                holder.set(w("element"), BOX)
                holder.set(w("uri"), str(n))
                holder.extend(deepcopy(c) for c in box)
                anchor.addprevious(holder)
            parent.remove(el)
            continue
        marker = etree.Element(MARKER)
        marker.set(w("n"), str(n))
        picture = (el.tag == w("drawing") and next(el.iter("{%s}blip" % A_NS), None) is not None
                   and not groups)
        text = "".join(t.text or "" for t in el.iter("{%s}t" % MATH))
        if text:
            marker.set(w("text"), text)
        marker.tail = el.tail
        if picture:                      # keep it so the HTML can show the picture
            el.addprevious(marker)
            marker.tail = None
        else:
            parent.replace(el, marker)
    return objects


def _simplify(root):
    """Reduce document.xml to what plain HTML can carry. Returns the objects
    (text boxes, shapes ...) that were replaced with numbered markers."""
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
        elif uri == W and name in BORDER_BAGS | MARGIN_BAGS:
            if not len(el):
                parent.remove(el)
            elif name in BORDER_BAGS:
                _plain_borders(el, name == "pBdr")
            else:
                _sides(el)
    _plain_text(root)
    objects = _take_objects(root)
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
    # Prefixes declared again further down (some generators do this) would make
    # the converter treat those elements as foreign.
    top = {}
    for el in root.iter():
        if isinstance(el.tag, str):
            for prefix, uri in el.nsmap.items():
                top.setdefault(prefix, uri)
    top = {p: u for p, u in top.items() if p and root.nsmap.get(p, u) == u}
    etree.cleanup_namespaces(root, top_nsmap=top)
    return objects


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
    source = parts
    parts = dict(parts)
    doc = main_part(parts)
    root = etree.fromstring(parts[doc], parser())
    _simplify(root)
    parts[doc] = _serialize(root)
    text, _stats = docx_to_html(parts)
    text = text.replace("x-ml{display:none}\n", "")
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
        if el.getparent() is None:
            continue
        kind = el.get("data-w")
        if el.tag == "x-ml":
            data = json.loads(el.get("data-x"))
            if data[0].endswith(":docxObject"):
                number = next((v for k, v in data[1].items() if k.endswith(":n")), "")
                label = next((v for k, v in data[1].items() if k.endswith(":text")), "")
                after = el.getnext() if not el.tail else None
                if after is not None and after.tag == "img":
                    after.set("class", "docx-object")
                    after.set("data-object", number)
                    _unwrap_html(el, keep_children=False)
                    continue
                if after is not None and after.tag == "x-ml":
                    _unwrap_html(after, keep_children=False)
                el.tag = "span"
                el.attrib.clear()
                el.set("class", "docx-object")
                el.set("data-object", number)
                el.text = label
                continue
            left_out[data[0]] += 1
            _unwrap_html(el, keep_children=False)
            continue
        if kind == "customXml" and BOX in (el.get("data-a") or ""):
            attrs = json.loads(el.get("data-a"))
            el.attrib.clear()
            el.set("class", "docx-textbox")
            el.set("data-object", next((v for k, v in attrs.items() if k.endswith(":uri")), ""))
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
        if el.tag == "style":
            el.set("class", "docx-styles")       # ours: not to be read back as page CSS
        for name in list(el.attrib):
            if name.startswith("data-") and name not in ("data-list", "data-object"):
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
    notes += missing_text(docx_paragraphs(source), html_paragraphs(out))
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
          "fuchsia": "FF00FF", "olive": "808000", "darkblue": "00008B", "darkred": "8B0000",
          "darkgreen": "006400", "darkgray": "A9A9A9", "darkgrey": "A9A9A9",
          "lightgray": "D3D3D3", "lightgrey": "D3D3D3", "dimgray": "696969",
          "lightblue": "ADD8E6", "lightgreen": "90EE90", "lightyellow": "FFFFE0",
          "crimson": "DC143C", "firebrick": "B22222", "royalblue": "4169E1",
          "steelblue": "4682B4", "midnightblue": "191970", "forestgreen": "228B22",
          "seagreen": "2E8B57", "gold": "FFD700", "brown": "A52A2A", "pink": "FFC0CB",
          "indigo": "4B0082", "violet": "EE82EE", "cyan": "00FFFF", "magenta": "FF00FF",
          "whitesmoke": "F5F5F5", "gainsboro": "DCDCDC", "slategray": "708090",
          "darkorange": "FF8C00", "tomato": "FF6347", "khaki": "F0E68C", "beige": "F5F5DC"}
INHERIT = {"text-align", "color", "font-family", "font-size", "font-weight", "font-style",
           "line-height", "text-transform", "font-variant", "text-decoration"}
NEW_TABLE = "docxNewTable"      # marks a table until dress_table has given it a look
SIDES_IN_ORDER = ("top", "left", "bottom", "right", "insideH", "insideV")
HARMLESS = {"border-collapse", "border-spacing", "box-sizing", "white-space", "list-style",
            "list-style-type", "list-style-position", "cursor", "table-layout",
            "word-wrap", "overflow-wrap", "word-break", "orphans", "widows"}
BREAKS = {"always", "page", "left", "right"}
SIDES = ("top", "right", "bottom", "left")
BLOCK = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "table", "div", "section", "article",
         "ul", "ol", "li", "blockquote", "main", "body", "html", "pre", "figure", "aside",
         "nav", "center", "hr", "figcaption", "address", "dl", "dt", "dd", "form", "fieldset"}
SKIP = {"script", "style", "head", "title", "meta", "link", "header", "footer", "x-ml"}
IMPLIED = {"b": [("font-weight", "bold")], "strong": [("font-weight", "bold")],
           "i": [("font-style", "italic")], "em": [("font-style", "italic")],
           "u": [("text-decoration", "underline")],
           "sup": [("vertical-align", "super")], "sub": [("vertical-align", "sub")],
           "mark": [("background-color", "yellow")],
           "code": [("font-family", '"Courier New"')], "tt": [("font-family", '"Courier New"')],
           "kbd": [("font-family", '"Courier New"')], "samp": [("font-family", '"Courier New"')]}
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
    m = re.fullmatch(r"rgba?\(\s*(\d+)\s*[, ]\s*(\d+)\s*[, ]\s*(\d+)\s*(?:[,/]\s*[\d.%]+\s*)?\)", v)
    if m and all(int(g) < 256 for g in m.groups()):
        return "#%02X%02X%02X" % tuple(int(g) for g in m.groups())
    return None


def _border(value):
    if value.strip().lower() in ("none", "0", "hidden"):
        return "none"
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
    relative = re.fullmatch(r"(\d*\.?\d+)(em|rem|%)", value.strip().lower())
    if name == "font-size" and relative:        # relative to an ordinary 12pt text size
        factor = float(relative.group(1)) / (100 if relative.group(2) == "%" else 1)
        return ["%.10gpt" % (round(factor * 24) / 2)]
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

    def __init__(self, parts, doc, scope, warn, objects=()):
        self.parts, self.doc, self.warn = parts, doc, warn
        self.ctx = Ctx(scope, warn)
        self.objects = list(objects)
        self.waiting = []          # text boxes to put in the next paragraph
        self.pw = self._prefix(scope, W, "w")
        self.pr = self._prefix(scope, R, "r")
        self.rels = _Rels(parts, doc)
        self.styles = self._style_ids()
        self.numbering = Numbering(parts, find_rel(parts, doc, "/numbering"))
        self.list_ids = self.numbering.ids
        self.inherited = []        # CSS that containers pass on to their paragraphs
        self.css_classes = set()   # classes of the page's own <style> rules
        self.break_next = False    # the next paragraph starts a new page
        self.pre = False
        self.changes = 0
        strike = [("--%s-strike" % self.pw, "1")]
        self.implied = dict(IMPLIED, s=strike, strike=strike)
        self.implied["del"] = strike
        self.implied["ins"] = [("text-decoration", "underline")]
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

    def note(self, message):
        if message not in self.warn:
            self.warn.append(message)

    def known(self, style):
        if style in self.css_classes and (self.styles is None or style not in self.styles):
            return False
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
            if name in ("margin", "padding") and 1 <= len(bits) <= 4:
                picks = {1: (0, 0, 0, 0), 2: (0, 1, 0, 1), 3: (0, 1, 2, 1), 4: (0, 1, 2, 3)}
                items += [(name + "-" + s, bits[i]) for s, i in zip(SIDES, picks[len(bits)])]
            elif name == "border":
                items += [("border-" + s, value) for s in ("top", "left", "bottom", "right")]
            elif name == "background":
                items += [("background-color", b) for b in bits if _color(b)][:1]
            elif name == "text-decoration-line":
                items.append(("text-decoration", value))
            else:
                items.append((name, value))
        own, runs = [], []
        kinds = (kind, "r") if kind == "p" else (kind,)
        for_runs = runs if kind == "p" else own

        def custom(element, attr=None):
            return "--%s-%s%s" % (self.pw, element, "-" + attr if attr else "")

        for name, value in items:
            low = value.strip().lower()
            if name.startswith("--"):
                if name in COMPLEX_OWNER[kind] or value[:1] not in ("[", "{"):
                    own.append((name, value))
                else:
                    self.note("ignored %s: raw document data is not read from plain HTML" % name)
                continue
            if name in HARMLESS or (kind in ("tbl", "tr", "tc") and name in INHERIT):
                continue                 # table text formatting is passed on to the paragraphs
            if kind in ("p", "r") and name == "text-decoration":
                if "line-through" in low:
                    for_runs.append((custom("strike"), "1"))
                if "underline" not in low:
                    continue
            if kind in ("p", "r") and name == "font-variant":
                if "small-caps" in low:
                    for_runs.append((custom("smallCaps"), "1"))
                continue
            if kind == "r" and name == "background-color" and _color(value):
                shade = _color(value)       # a highlighter colour if there is one, else shading
                pen = next((c for c, code in COLORS.items() if "#" + code == shade and
                            CODECS["r"][OWNER["r"][name]].dec({name: c})), None)
                if pen:
                    own.append((name, pen))
                else:
                    own += [(custom("shd", "val"), "clear"), (custom("shd", "fill"), shade[1:])]
                continue
            if kind == "p" and name in ("page-break-before", "break-before"):
                if low in BREAKS:
                    own.append((custom("pageBreakBefore"), "1"))
                continue
            if kind == "p" and name in ("page-break-after", "break-after"):
                if low in BREAKS:
                    self.break_next = True
                elif low == "avoid":
                    own.append((custom("keepNext"), "1"))
                continue
            if kind == "p" and name in ("page-break-inside", "break-inside"):
                if low == "avoid":
                    own.append((custom("keepLines"), "1"))
                continue
            if kind == "p" and name == "line-height" and re.search(r"[a-z]", low) and _length(low):
                own.append((custom("spacing", "line"), str(round(float(_length(low)[:-2]) * 20))))
                own.append((custom("spacing", "lineRule"), "exact"))
                continue
            if kind in ("tbl", "tc") and name == "width" and re.fullmatch(r"\d*\.?\d+%", low):
                element = "tblW" if kind == "tbl" else "tcW"
                own.append((custom(element, "w"), str(round(float(low[:-1]) * 50))))
                own.append((custom(element, "type"), "pct"))
                continue
            if kind == "tc" and name == "vertical-align":
                where = {"top": "top", "middle": "center", "center": "center",
                         "bottom": "bottom"}.get(low)
                if where:
                    own.append((custom("vAlign", "val"), where))
                continue
            if kind == "tr" and name in ("height", "min-height"):
                if _length(low):
                    own.append((custom("trHeight", "val"),
                                str(round(float(_length(low)[:-2]) * 20))))
                continue
            if name in COMPLEX_OWNER[kind]:
                fitted = _length(value) if name.startswith("padding-") else _border(value)
                if fitted:
                    own.append((name, fitted))
                continue
            k = next((k for k in kinds if name in OWNER[k]), None)
            if k is None:
                self.note("CSS property %s is not supported here and was ignored" % name)
                continue
            codec = CODECS[k][OWNER[k][name]]
            if isinstance(codec, Toggle):
                fitted = TOGGLES[name](low)
            else:
                fitted = next((c for c in _candidates(name, value) if codec.dec({name: c})), None)
            if fitted is None:
                if low not in NO_VALUE:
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

    def style_of(self, node):
        """The style attribute, plus what old-fashioned attributes and tags mean."""
        tag, extra = local(node), []
        if tag == "th":
            extra.append("font-weight:bold")
        if tag == "center":
            extra.append("text-align:center")
        align = (node.get("align") or "").lower()
        if align in ("left", "center", "right", "justify") and tag not in ("table", "img"):
            extra.append("text-align:" + align)
        if node.get("bgcolor"):
            extra.append("background-color:" + node.get("bgcolor"))
        if node.get("valign") and tag in ("td", "th"):
            extra.append("vertical-align:" + node.get("valign"))
        width = node.get("width") or ""
        if tag in ("table", "td", "th") and re.fullmatch(r"\d+%?", width):
            extra.append("width:" + (width if width.endswith("%") else width + "px"))
        if tag == "font":
            if node.get("color"):
                extra.append("color:" + node.get("color"))
            if node.get("face"):
                extra.append("font-family:" + node.get("face"))
        return ";".join(extra + [node.get("style") or ""])

    @staticmethod
    def passed_on(style):
        return ";".join("%s:%s" % (n, v) for n, v in parse_style(style) if n.lower() in INHERIT)

    def blocks(self, src, dst):
        pending = []

        def flush():
            if any(not isinstance(n, str) or n.strip() for n in pending):
                self.paragraph(None, dst, nodes=list(pending))
            pending.clear()

        for node in _nodes(src):
            tag = "" if isinstance(node, str) else local(node)
            if isinstance(node, str) or (tag and tag not in BLOCK and tag not in SKIP):
                pending.append(node)
                continue
            if not tag:
                continue
            if tag in SKIP:
                if tag in ("header", "footer") and "".join(node.itertext()).strip():
                    self.note("the header and footer come from the template; "
                              "the ones written in the HTML were not used")
                continue
            flush()
            if tag == "div" and "docx-textbox" in (node.get("class") or "").split():
                self.textbox(node, dst)
            elif tag == "table":
                self.flush_objects(dst)
                self.table(node, dst)
            elif tag in ("ul", "ol"):
                self.list(node, dst, 0, None)
            elif tag in ("p", "li", "dt", "dd", "figcaption") or re.fullmatch(r"h[1-6]", tag):
                self.paragraph(node, dst)
            elif tag == "pre":
                self.paragraph(node, dst, pre=True)
            elif tag == "hr":
                rule = etree.SubElement(dst, "p")
                rule.set("style", "border-bottom:0.75pt solid")
                self.place(rule)
            else:
                style = self.style_of(node)
                css = {n.lower(): v.strip().lower() for n, v in parse_style(style)}
                if css.get("page-break-before", css.get("break-before")) in BREAKS:
                    self.break_next = True
                if (css.get("display", "").endswith(("flex", "grid")) or "columns" in css
                        or "column-count" in css):
                    self.note("side-by-side layout (flex, grid or columns) is not supported; "
                              "the parts were placed one under another. Use a table")
                passed = self.passed_on(style)
                if tag == "blockquote":
                    passed += ";margin-left:36pt;margin-right:36pt"
                self.inherited.append(passed)
                self.blocks(node, dst)
                self.inherited.pop()
                if css.get("page-break-after", css.get("break-after")) in BREAKS:
                    self.break_next = True
        flush()

    def paragraph(self, node, dst, list_key=None, nodes=None, pre=False):
        tag = local(node) if node is not None else ""
        p = etree.SubElement(dst, "p")
        new_page, self.break_next = self.break_next, False
        style = ";".join(self.inherited + [self.style_of(node) if node is not None else ""])
        if pre:
            style = 'font-family:"Courier New";' + style
        own, runs = self.decls(style, "p")
        if new_page and not any(n.endswith("-pageBreakBefore") for n, _v in own):
            own.insert(0, ("--%s-pageBreakBefore" % self.pw, "1"))
        classes = (node.get("class") or "").split() if node is not None else []
        style = next((c for c in classes if c not in self.css_classes
                      or (self.styles and c in self.styles)), None)
        if style is None and re.fullmatch(r"h[1-6]", tag):
            style = "Heading" + tag[1]
            if self.styles is not None and style not in self.styles:
                style, runs = None, [("font-weight", "bold")] + runs
        for fallback_tag, fallback in (("li", "ListParagraph"), ("caption", "Caption")):
            if style is None and tag == fallback_tag and self.styles and fallback in self.styles:
                style = fallback
        if self.known(style):
            p.set("class", style)
        key = (node.get("data-list") if node is not None else None) or list_key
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
        self.place(p)
        self.start_paragraph()
        self.pre = pre
        self.inline(nodes if nodes is not None else _nodes(node), p, runs, None, None)
        self.pre = False
        self.end_paragraph()

    def list(self, node, dst, level, number):
        """<ul> / <ol>: every <ol> that is not inside another one is a new list
        that starts again at 1 (or at its start attribute)."""
        tag, level = local(node), min(level, 8)
        style = self.style_of(node)
        if tag == "ol":
            css = {n.lower(): v.strip().lower() for n, v in parse_style(style)}
            fmt = OL_TYPES.get(node.get("type") or "") or OL_TYPES.get(css.get("list-style-type", ""))
            start = node.get("start") if (node.get("start") or "").isdigit() else None
            fresh = number is None
            if fresh:
                number = self.numbering.number("ol")
            if fresh or fmt or start:
                self.numbering.override(number, level, start or "1", fmt)
            current = number
        else:
            current = self.numbering.bullets()
        self.numbering.ensure(current, level, tag)
        self.inherited.append(self.passed_on(style))
        for item in node:
            kind = local(item)
            if kind == "li":
                self.item(item, dst, "%s-%d" % (current, level), level,
                          number if tag == "ol" else None)
            elif kind in ("ul", "ol"):
                self.list(item, dst, level + 1, number if tag == "ol" else None)
            elif kind:
                self.blocks(item, dst)
        self.inherited.pop()

    def item(self, item, dst, key, level, number):
        """One <li>: its first paragraph carries the number, the rest follows it."""
        pending, first = [], True

        def flush():
            nonlocal first
            if any(not isinstance(n, str) or n.strip() for n in pending):
                self.paragraph(item, dst, key if first else None, nodes=list(pending))
                first = False
            pending.clear()

        for node in _nodes(item):
            tag = "" if isinstance(node, str) else local(node)
            if tag not in BLOCK:
                pending.append(node)
                continue
            flush()
            if tag in ("ul", "ol"):
                self.list(node, dst, level + 1, number)
            elif tag == "p":
                if first:
                    node.tag = "li"
                self.paragraph(node, dst, key if first else None)
                first = False
            else:
                holder = etree.Element("div")
                holder.append(deepcopy(node))
                holder[0].tail = None
                self.blocks(holder, dst)
        flush()

    def table(self, node, dst):
        for child in node:
            if local(child) == "caption" and "".join(child.itertext()).strip():
                self.paragraph(child, dst)
        table = etree.SubElement(dst, "table")
        style = next((c for c in (node.get("class") or "").split()
                      if c not in self.css_classes or (self.styles and c in self.styles)), None)
        if self.known(style):
            table.set("class", style)
        css = self.style_of(node)
        plain = self._plain(node, css, style, table.get("class"))
        if (node.get("border") or "0").strip() not in ("0", ""):
            line = "0.5pt solid #000000"
            css = "border:%s;--w-border-insideH:%s;--w-border-insideV:%s;%s" % (line, line, line, css)
        own, _runs = self.decls(css, "tbl")
        if plain:
            own.append(("--%s-%s" % (self.pw, NEW_TABLE), "1"))     # see dress_table
        if own:
            table.set("style", self._style(own))
        spans = {}                 # grid column -> cells a rowspan still covers

        def rows(container, head=False):
            for child in container:
                tag = local(child)
                if tag in ("thead", "tbody", "tfoot"):
                    rows(child, tag == "thead")
                elif tag == "tr":
                    self.row(child, table, spans, head)

        self.inherited.append(self.passed_on(css))
        rows(node)
        self.inherited.pop()

    def _plain(self, node, css, asked, used):
        """Is this a table that says nothing about its lines? Tables that come from
        Word say something (--w-...), and "border: none" is an answer too."""
        def lines(style):
            return any(n.lower().startswith("border") and n.lower() not in HARMLESS
                       for n, _v in parse_style(style))
        if used or node.get("border") is not None or lines(css) or "Borders" in css \
                or ("--w-" in css and not asked):
            return False
        return not any(lines(self.style_of(cell)) for cell in node.iter("td", "th"))

    def row(self, node, table, spans, head=False):
        tr = etree.SubElement(table, "tr")
        css = self.style_of(node)
        own, _runs = self.decls(css, "tr")
        if head:
            own.append(("--%s-tblHeader" % self.pw, "1"))
        if own:
            tr.set("style", self._style(own))
        at = [0]

        def carried():             # cells covered by a rowspan from a row above
            while at[0] in spans:
                left, width, decls = spans[at[0]]
                merged = etree.SubElement(tr, "td")
                merged.set("style", self._style(decls + [("--%s-vMerge" % self.pw, "1")]))
                if left <= 1:
                    del spans[at[0]]
                else:
                    spans[at[0]] = (left - 1, width, decls)
                at[0] += width

        self.inherited.append(self.passed_on(css))
        for cell in node:
            if local(cell) not in ("td", "th"):
                continue
            carried()
            td = etree.SubElement(tr, "td")
            cell_css = self.style_of(cell)
            own, _runs = self.decls(cell_css, "tc")
            span = cell.get("colspan") or ""
            width = int(span) if span.isdigit() and int(span) > 1 else 1
            if width > 1 and not any(n == "--w-gridSpan-val" for n, _v in own):
                own.append(("--%s-gridSpan-val" % self.pw, span))
            down = cell.get("rowspan") or ""
            if down.isdigit() and int(down) > 1:
                spans[at[0]] = (int(down) - 1, width, list(own))
                own = own + [("--%s-vMerge-val" % self.pw, "restart")]
            if own:
                td.set("style", self._style(own))
            self.inherited.append(self.passed_on(cell_css))
            self.blocks(cell, td)
            self.flush_objects(td)
            self.inherited.pop()
            at[0] += width
        carried()
        self.inherited.pop()

    # ---- objects kept from the template

    def object(self, number):
        if (number or "").isdigit() and 0 < int(number) <= len(self.objects):
            return self.objects[int(number) - 1]
        self.note("object \"%s\" is not in the template" % (number or ""))
        return None

    def textbox(self, node, dst):
        number = node.get("data-object")
        if self.object(number) is None or not _boxes(self.object(number)):
            self.note("a text box could not be matched to the template; "
                      "its text was placed as ordinary paragraphs")
            self.blocks(node, dst)
        elif self.waiting and self.waiting[-1][0] == number:
            self.waiting[-1][1].append(node)
        else:
            self.waiting.append((number, [node]))

    def place(self, p):
        """Put the waiting text boxes at the start of paragraph p."""
        waiting, self.waiting = self.waiting, []
        for number, nodes in waiting:
            obj = deepcopy(self.objects[int(number) - 1])
            for group in _boxes(obj):
                for box, node in zip(group, nodes):
                    shaped = etree.Element("div")
                    self.blocks(node, shaped)
                    self.flush_objects(shaped)
                    for child in list(box):
                        box.remove(child)
                    dec_blocks(shaped, box, self.ctx)
                    if not len(box):
                        etree.SubElement(box, W_P)
            holder = etree.SubElement(p, "span")
            etree.SubElement(holder, "x-ml").set("data-x", jdump(to_json(obj)))
        self.cur = None

    def flush_objects(self, dst):
        if self.waiting:
            self.place(etree.SubElement(dst, "p"))

    def placed(self, node, target, key, decls, style):
        """<span class="docx-object" data-object="3">: object 3 of the template."""
        obj = self.object(node.get("data-object"))
        if obj is None:
            return False
        if split(obj.tag)[0] == MATH:
            holder = target
            self.cur = None
        else:
            holder = self.run(target, key, decls, style)
        etree.SubElement(holder, "x-ml").set("data-x", jdump(to_json(deepcopy(obj))))
        return True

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
        if self.pre:                    # <pre>: line breaks and spaces are kept
            span = self.run(target, key, decls, style)
            for i, line in enumerate(text.strip("\n").split("\n")):
                if i:
                    etree.SubElement(span, "br")
                obj, attr = (span[-1], "tail") if len(span) else (span, "text")
                setattr(obj, attr, (getattr(obj, attr) or "") + line)
            return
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
            elif "docx-object" in classes and node.get("data-object") is not None:
                if not self.placed(node, target, key, decls, style) and tag == "img":
                    self.image(node, self.run(target, key, decls, style))
            elif tag == "img":
                self.image(node, self.run(target, key, decls, style))
            elif tag == "input":
                kind = (node.get("type") or "text").lower()
                if kind in ("checkbox", "radio"):
                    self.text("\u2611" if node.get("checked") is not None else "\u2610",
                              target, key, decls, style)
                elif kind in ("text", "date", "number", "email") and node.get("value"):
                    self.text(node.get("value"), target, key, decls, style)
            elif tag in ("del", "ins") and local(target) == "p":
                # a real tracked change, so it can be accepted or rejected in Word
                self.changes += 1
                wrapper = etree.SubElement(target, tag)
                wrapper.set("data-w", tag)
                wrapper.set("data-a", jdump({self.pw + ":id": str(9000 + self.changes),
                                             self.pw + ":author": "Assistant"}))
                own, _runs = self.decls(self.style_of(node), "r")
                self.cur = None
                self.inline(_nodes(node), wrapper, decls + own, style, object())
                self.cur = None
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
                self.inline(_nodes(node), wrapper, decls, link, object())
                self.cur = None
            else:
                own, _runs = self.decls(self.style_of(node), "r")
                named = next((c for c in classes if c != "docx-tab"), None)
                named = named if named and self.known(named) else style
                merged = decls + self.implied.get(tag, []) + own
                inner = object()         # runs never merge across elements
                if not (node.text or len(node)) and merged:
                    self.run(target, inner, merged, named)      # formatting of an empty line
                self.inline(_nodes(node), target, merged, named, inner)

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

    def _override(self, part_name, content_type):
        root = etree.fromstring(self.parts["[Content_Types].xml"])
        ns = etree.QName(root).namespace
        override = etree.SubElement(root, "{%s}Override" % ns)
        override.set("PartName", part_name)
        override.set("ContentType", content_type)
        self.parts["[Content_Types].xml"] = _serialize(root)

    def save(self):
        self.numbering.save(posixpath.dirname(self.doc), self.rels, self._override)
        self.rels.save(self.parts)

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


def _lined(table, styles):
    """Does a reader see lines or shading that come from the table or its style?"""
    def seen(root):
        return any(side.get(W_VAL) not in (None, "nil", "none")
                   for bag in root.iter(w("tblBorders"), w("tcBorders")) for side in bag) \
            or any((s.get(w("fill")) or "auto").lower() not in ("auto", "ffffff") for s in root.iter(w("shd")))
    pr = table.find(w("tblPr"))
    if pr is None:
        return False
    if any(seen(bag) for bag in pr.findall(w("tblBorders"))):
        return True
    ref, done = pr.find(w("tblStyle")), set()
    name = ref.get(W_VAL) if ref is not None else None
    while name in styles and name not in done:
        done.add(name)
        if seen(styles[name]):
            return True
        based = styles[name].find(w("basedOn"))
        name = based.get(W_VAL) if based is not None else None
    return False


def _row_texts(table):
    return {"|".join("".join(t.text or "" for t in tc.iter(W_T)).strip() for tc in tr.findall(w("tc")))
            for tr in table.findall(w("tr"))} - {""}


def dress_table(table, models, styles):
    """Give a new table without a look of its own the look of the first model that
    has one, else the Table Grid style, else thin lines. models: tables of the
    document, the nearest first. Returns False if the table is not a new one."""
    pr = table.find(w("tblPr"))
    mark = pr.find(w(NEW_TABLE)) if pr is not None else None
    if mark is None:
        return False
    pr.remove(mark)
    texts = _row_texts(table)
    model = None
    for old in models:
        if _lined(old, styles):
            model = model if model is not None else old
        elif texts & _row_texts(old):
            return False                    # an old table that never had lines
    if model is not None:
        for name in ("tblStyle", "tblBorders", "tblCellMar"):
            part = model.find("%s/%s" % (w("tblPr"), w(name)))
            if part is not None and pr.find(w(name)) is None:
                pr.append(deepcopy(part))
    elif "TableGrid" in styles:
        etree.SubElement(pr, w("tblStyle")).set(W_VAL, "TableGrid")
    else:
        lines = etree.SubElement(pr, w("tblBorders"))
        for side in SIDES_IN_ORDER:
            line = etree.SubElement(lines, w(side))
            for key, value in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", "auto")):
                line.set(w(key), value)
    _sort(pr, TBLPR_ORDER)
    return True


def _dress_tables(body, template, styles):
    old = list(template.iter(w("tbl")))
    for table in list(body.iter(w("tbl"))):
        near = [t for t in table.itersiblings(w("tbl"), preceding=True)] + old
        if not dress_table(table, near, styles):
            continue
        before, after = table.getprevious(), table.getnext()     # Word joins tables that touch
        if before is not None and before.tag == w("tbl"):
            table.addprevious(etree.Element(W_P))
        if after is not None and after.tag == w("tbl"):
            table.addnext(etree.Element(W_P))


def _gather(start, sections):
    """Move what was written outside every <div class="docx-section"> to the end of
    the section before it (or the start of the first), so that it is not lost."""
    inside, holders = set(sections), set()
    for section in sections:
        holders.update(section.iterancestors())
    early, seen = [], []

    def take(node):
        if seen:
            seen[-1].append(node)
        else:
            early.append(node)

    def loose(text):
        if text and text.strip():
            p = etree.Element("p")
            p.text = text.strip()
            take(p)

    def walk(holder):
        text, holder.text = holder.text, None
        loose(text)
        for child in list(holder):
            tail, child.tail = child.tail, None
            if child in inside:
                seen.append(child)
            elif child in holders:
                walk(child)
            elif isinstance(child.tag, str) and local(child) not in SKIP:
                take(child)
            loose(tail)
    walk(start)
    if early:
        first = sections[0]
        text, first.text = first.text, None
        for n, node in enumerate(early):
            first.insert(n, node)
        early[-1].tail = text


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
        if rpr is not None and p.find("%s/%s" % (W_PPR, W_RPR)) is None:
            ppr = p.find(W_PPR)
            if ppr is None:
                ppr = etree.Element(W_PPR)
                p.insert(0, ppr)
            ppr.append(deepcopy(rpr))
            sort_ppr(ppr)
    for r in list(body.iter(W_R)):
        if all(c.tag == W_RPR for c in r):
            r.getparent().remove(r)
    for change in body.iter(w("del")):
        for t in list(change.iter(W_T)):
            t.tag = w("delText")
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
    builder = _Builder(parts, doc, scope, warn, _simplify(deepcopy(root)))

    html = clean_model_output(html, warn)
    page = parse_html(html)
    builder.css_classes = apply_style_blocks(page, local)
    start = next((el for el in page.iter() if local(el) == "body"), None)
    if start is None:                   # a bare fragment such as one <table>
        start = etree.Element("body")
        start.append(page)
    for outer in reversed([start] + list(start.iterancestors())):
        builder.inherited.append(builder.passed_on(builder.style_of(outer)))
    sections = [el for el in start.iter()
                if local(el) == "div" and "docx-section" in (el.get("class") or "").split()]
    sectioned = bool(sections)
    if sectioned:
        _gather(start, sections)
    sections = sections or [start]

    setups = [deepcopy(s) for s in body.iter(w("sectPr"))]
    final, inner = (setups[-1], setups[:-1]) if setups else (None, [])
    if not sectioned and inner:         # free-form HTML: one section, set up like the first
        final, inner = inner[0], []
    template = deepcopy(body)
    for child in list(body):
        body.remove(child)
    ctx = Ctx(scope, warn)
    for i, section in enumerate(sections):
        shaped = etree.Element("div")
        builder.blocks(section, shaped)
        builder.flush_objects(shaped)
        dec_blocks(shaped, body, ctx)
        setup = (inner[min(i, len(inner) - 1)] if inner else final) if i < len(sections) - 1 else None
        if setup is not None:
            last = body[-1] if len(body) and body[-1].tag == W_P else etree.SubElement(body, W_P)
            ppr = last.find(W_PPR)
            if ppr is None:
                ppr = etree.Element(W_PPR)
                last.insert(0, ppr)
            ppr.append(deepcopy(setup))
    name = find_rel(parts, doc, "/styles")
    styles = etree.fromstring(parts[name]).iter(w("style")) if name else ()
    _dress_tables(body, template, {s.get(w("styleId")): s for s in styles})
    _finish(body)
    if final is not None:
        body.append(final)
    builder.save()
    parts[doc] = _serialize(root)
    warn += html_text_reached(html, parts)
    return parts, warn
