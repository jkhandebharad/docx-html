"""Property bags (w:rPr, w:pPr, w:sectPr, ...) <-> inline CSS.

Every child of a property element becomes one or more CSS declarations:

1. real CSS when a codec exists       ``<w:b/>``                 -> ``font-weight:bold``
2. a readable custom property         ``<w:keepNext/>``          -> ``--w-keepNext:1``
                                      ``<w:spacing w:after=..>`` -> ``--w-spacing-after:160``
3. exact JSON in a custom property    anything with children     -> ``--w-pBdr:[...]``

All three are exactly invertible; moving a property from 2/3 to 1 only
improves how the HTML looks in a browser, never whether data survives.
"""
import json
import re
from collections import Counter

from lxml import etree

from .xmljson import W, attrs_json, from_json, jdump, qtag, resolve, split, to_json

NAME = re.compile(r"[A-Za-z0-9_]+")
SAFE = re.compile(r"[^\s;\[\"'\\][^;\"'\\\n\r\t]*")
INT = re.compile(r"-?\d+")
HEX6 = re.compile(r"[0-9A-Fa-f]{6}")


class Stats:
    def __init__(self):
        self.total = 0          # elements in natively converted parts
        self.css = 0            # property elements shown as real CSS
        self.custom = 0         # property elements as --w-* custom properties
        self.json = 0           # elements carried inside JSON
        self.json_tags = Counter()

    def fallback(self, el):
        self.json += sum(1 for _ in el.iter())
        self.json_tags[qtag(el)] += 1


def safe(value):
    return bool(SAFE.fullmatch(value)) and value == value.strip()


# ---- value converters: (to_css, from_css); from_css(to_css(v)) must equal v

def scaled(div, unit):
    pattern = re.compile(r"\s*(-?\d+(?:\.\d+)?)" + unit + r"\s*")

    def to_css(v):
        if not INT.fullmatch(v):
            return None
        return "%.10g%s" % (int(v) / div, unit)

    def from_css(c):
        m = pattern.fullmatch(c)
        return str(round(float(m.group(1)) * div)) if m else None

    return to_css, from_css


TW = scaled(20, "pt")      # twentieths of a point
HP = scaled(2, "pt")       # half-points
LINE = scaled(240, "")     # 240ths of a line


def mapped(table):
    inverse = {v: k for k, v in table.items()}
    return (lambda v: table.get(v)), (lambda c: inverse.get(c.strip()))


def _color_to(v):
    return "#" + v if HEX6.fullmatch(v) else None


def _color_from(c):
    c = c.strip()
    return c[1:] if c.startswith("#") and HEX6.fullmatch(c[1:]) else None


def _font_to(v):
    if not v or v != v.strip() or re.search(r'[";\\\n\r\t]', v):
        return None
    return '"%s"' % v


def _font_from(c):
    c = c.strip()
    if c.startswith('"') and '"' in c[1:]:
        return c[1:c.index('"', 1)]
    first = c.split(",")[0].strip().strip("'")
    return first or None


HIGHLIGHT = mapped({
    "yellow": "yellow", "green": "lime", "cyan": "aqua", "magenta": "fuchsia",
    "blue": "blue", "red": "red", "darkBlue": "navy", "darkCyan": "teal",
    "darkGreen": "green", "darkMagenta": "purple", "darkRed": "maroon",
    "darkYellow": "olive", "darkGray": "gray", "lightGray": "silver",
    "black": "black", "white": "white"})
JC = mapped({"left": "left", "center": "center", "right": "right",
             "both": "justify", "start": "start", "end": "end"})
VALIGN = mapped({"superscript": "super", "subscript": "sub"})
UNDERLINE = mapped({"single": "underline"})


# ---- codecs: enc(attrs) -> (declarations, consumed attr names); dec(css) -> attrs

class Fields:
    """Each attribute maps independently to one CSS property."""

    def __init__(self, *fields):
        self.fields = fields
        self.css = {f[1] for f in fields}

    def enc(self, attrs):
        decls, used = [], set()
        for attr, prop, to_css, from_css in self.fields:
            if attr in attrs:
                css = to_css(attrs[attr])
                if css is not None and from_css(css) == attrs[attr]:
                    decls.append((prop, css))
                    used.add(attr)
        return decls, used

    def dec(self, css):
        out = {}
        for attr, prop, _to, from_css in self.fields:
            if prop in css:
                value = from_css(css[prop])
                if value is not None:
                    out[attr] = value
        return out


class Toggle:
    """On/off property: <w:b/> is on, <w:b w:val="0"/> is off."""

    def __init__(self, prop, on, off):
        self.prop, self.on, self.off = prop, on, off
        self.css = {prop}

    def enc(self, attrs):
        if not attrs:
            return [(self.prop, self.on)], set()
        if attrs == {"val": "0"}:
            return [(self.prop, self.off)], {"val"}
        return [], set()

    def dec(self, css):
        value = css.get(self.prop)
        return {"val": "0"} if value is not None and value.strip() == self.off else {}


class Spacing(Fields):
    def __init__(self):
        super().__init__(("before", "margin-top", *TW), ("after", "margin-bottom", *TW))
        self.css |= {"line-height"}

    def enc(self, attrs):
        decls, used = super().enc(attrs)
        if attrs.get("lineRule") == "auto" and "line" in attrs:
            css = LINE[0](attrs["line"])
            if css is not None and LINE[1](css) == attrs["line"]:
                decls.append(("line-height", css))
                used |= {"line", "lineRule"}
        return decls, used

    def dec(self, css):
        out = super().dec(css)
        if "line-height" in css:
            line = LINE[1](css["line-height"])
            if line is not None:
                out.update(line=line, lineRule="auto")
        return out


class Ind(Fields):
    def __init__(self):
        super().__init__(("left", "margin-left", *TW), ("right", "margin-right", *TW))
        self.css |= {"text-indent"}

    @staticmethod
    def _indent(css):
        tw = TW[1](css)
        if tw is None:
            return {}
        return {"hanging": tw[1:]} if tw.startswith("-") else {"firstLine": tw}

    def enc(self, attrs):
        decls, used = super().enc(attrs)
        first, hanging = attrs.get("firstLine"), attrs.get("hanging")
        if first is not None and hanging is None and re.fullmatch(r"\d+", first):
            css = TW[0](first)
            if self._indent(css) == {"firstLine": first}:
                decls.append(("text-indent", css))
                used.add("firstLine")
        elif hanging is not None and first is None and re.fullmatch(r"[1-9]\d*", hanging):
            css = TW[0]("-" + hanging)
            if self._indent(css) == {"hanging": hanging}:
                decls.append(("text-indent", css))
                used.add("hanging")
        return decls, used

    def dec(self, css):
        out = super().dec(css)
        if "text-indent" in css:
            out.update(self._indent(css["text-indent"]))
        return out


class Width:
    """w:tcW / w:tblW in twips -> width."""
    css = {"width"}

    def enc(self, attrs):
        if attrs.get("type") == "dxa" and "w" in attrs:
            css = TW[0](attrs["w"])
            if css is not None and TW[1](css) == attrs["w"]:
                return [("width", css)], {"w", "type"}
        return [], set()

    def dec(self, css):
        width = TW[1](css.get("width", ""))
        return {"w": width, "type": "dxa"} if width is not None else {}


SHD = Fields(("fill", "background-color", _color_to, _color_from))

CODECS = {
    "r": {
        "b": Toggle("font-weight", "bold", "normal"),
        "i": Toggle("font-style", "italic", "normal"),
        "caps": Toggle("text-transform", "uppercase", "none"),
        "color": Fields(("val", "color", _color_to, _color_from)),
        "sz": Fields(("val", "font-size", *HP)),
        "rFonts": Fields(("ascii", "font-family", _font_to, _font_from)),
        "u": Fields(("val", "text-decoration", *UNDERLINE)),
        "highlight": Fields(("val", "background-color", *HIGHLIGHT)),
        "vertAlign": Fields(("val", "vertical-align", *VALIGN)),
    },
    "p": {
        "jc": Fields(("val", "text-align", *JC)),
        "spacing": Spacing(),
        "ind": Ind(),
        "shd": SHD,
    },
    "sect": {
        "pgSz": Fields(("w", "width", *TW), ("h", "min-height", *TW)),
        "pgMar": Fields(("top", "padding-top", *TW), ("right", "padding-right", *TW),
                        ("bottom", "padding-bottom", *TW), ("left", "padding-left", *TW)),
    },
    "tbl": {"tblW": Width(), "shd": SHD},
    "tr": {},
    "tc": {"tcW": Width(), "shd": SHD},
    "style": {},
}
OWNER = {kind: {prop: local for local, codec in codecs.items() for prop in codec.css}
         for kind, codecs in CODECS.items()}

# w:pPr children must be in schema order; used to place properties added in HTML.
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
             "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
             "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
             "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
             "suppressOverlap", "jc", "textDirection", "textAlignment",
             "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
             "pPrChange"]


# ---- codecs for property elements that have children

class Tabs:
    """--w-tabs: left 36pt, right 468pt dot"""
    props = {"--w-tabs"}

    def enc(self, el, parent_ns):
        if el.attrib or el.nsmap != parent_ns or not len(el):
            return None
        parts = []
        for tab in el:
            if tab.tag != "{%s}tab" % W or len(tab):
                return None
            attrs = {}
            for key, value in tab.attrib.items():
                uri, local = split(key)
                if uri != W or local not in ("val", "pos", "leader"):
                    return None
                attrs[local] = value
            pos = TW[0](attrs.get("pos", ""))
            if (pos is None or TW[1](pos) != attrs["pos"]
                    or not re.fullmatch(r"[A-Za-z]+", attrs.get("val", ""))
                    or not re.fullmatch(r"[A-Za-z]+", attrs.get("leader", "x"))):
                return None
            parts.append(" ".join(filter(None, [attrs["val"], pos, attrs.get("leader")])))
        return [("--w-tabs", ", ".join(parts))]

    def dec(self, decls, pr):
        tabs = etree.SubElement(pr, "{%s}tabs" % W)
        for part in decls[0][1].split(","):
            bits = part.split()
            if len(bits) < 2 or TW[1](bits[1]) is None:
                continue
            tab = etree.SubElement(tabs, "{%s}tab" % W)
            tab.set("{%s}val" % W, bits[0])
            if len(bits) > 2:
                tab.set("{%s}leader" % W, bits[2])
            tab.set("{%s}pos" % W, TW[1](bits[1]))


class Borders:
    """w:tcBorders / w:tblBorders / w:pBdr -> border-top:0.5pt solid #000000 ...

    A paragraph border's distance from the text (w:space) is padding-top etc.
    """
    SIDES = {"top": "border-top", "left": "border-left", "bottom": "border-bottom",
             "right": "border-right", "insideH": "--w-border-insideH",
             "insideV": "--w-border-insideV", "between": "--w-border-between",
             "bar": "--w-border-bar"}
    LINES = {"single": "solid", "double": "double", "dashed": "dashed", "dotted": "dotted"}
    VALUE = re.compile(r"(\d+(?:\.\d+)?)pt (\w+)(?: #([0-9A-Fa-f]{6}))?")
    NONE = {"val": "nil", "sz": "0", "space": "0", "color": "auto"}
    PADDED = ("top", "left", "bottom", "right")

    def __init__(self, local, padding=False):
        self.local = local
        self.padding = padding
        self.props = set(self.SIDES.values())
        if padding:
            self.props |= {"padding-" + s for s in self.PADDED}

    def _side(self, css, pad=None):
        if css.strip() == "none":
            return dict(self.NONE)
        m = self.VALUE.fullmatch(css.strip())
        line = {v: k for k, v in self.LINES.items()}.get(m.group(2)) if m else None
        if line is None:
            return None
        space = "0"
        if pad is not None:
            m2 = re.fullmatch(r"(\d+)pt", pad.strip())
            space = m2.group(1) if m2 else "0"
        return {"val": line, "sz": str(round(float(m.group(1)) * 8)), "space": space,
                "color": m.group(3) or "auto"}

    def enc(self, el, parent_ns):
        if el.attrib or el.nsmap != parent_ns or not len(el):
            return None
        decls = []
        for side in el:
            uri, local = split(side.tag)
            if uri != W or local not in self.SIDES or len(side):
                return None
            attrs = {}
            for key, value in side.attrib.items():
                attr_uri, attr = split(key)
                if attr_uri != W:
                    return None
                attrs[attr] = value
            if attrs == self.NONE:
                decls.append((self.SIDES[local], "none"))
                continue
            if (set(attrs) != {"val", "sz", "space", "color"} or attrs["val"] not in self.LINES
                    or not attrs["sz"].isdigit()):
                return None
            css = "%.10gpt %s" % (int(attrs["sz"]) / 8, self.LINES[attrs["val"]])
            if HEX6.fullmatch(attrs["color"]):
                css += " #" + attrs["color"]
            pad = None
            if attrs["space"] != "0" and self.padding and local in self.PADDED:
                pad = attrs["space"] + "pt"
            if self._side(css, pad) != attrs:
                return None
            decls.append((self.SIDES[local], css))
            if pad:
                decls.append(("padding-" + local, pad))
        return decls if len({d[0] for d in decls}) == len(decls) else None

    def dec(self, decls, pr):
        el = etree.SubElement(pr, "{%s}%s" % (W, self.local))
        names = {v: k for k, v in self.SIDES.items()}
        pads = {prop[8:]: css for prop, css in decls if prop.startswith("padding-")}
        for prop, css in decls:
            if prop not in names:
                continue
            attrs = self._side(css, pads.get(names[prop]))
            if attrs is not None:
                side = etree.SubElement(el, "{%s}%s" % (W, names[prop]))
                for attr, value in attrs.items():
                    side.set("{%s}%s" % (W, attr), value)
        if not len(el):
            pr.remove(el)


class Margins:
    """w:tcMar -> padding-top ... on the cell; w:tblCellMar -> --w-cell-padding-top ...
    on the table (the default for its cells)."""
    SIDES = ("top", "left", "bottom", "right")

    def __init__(self, local, prefix):
        self.local, self.prefix = local, prefix
        self.props = {prefix + s for s in self.SIDES}

    def enc(self, el, parent_ns):
        if el.attrib or el.nsmap != parent_ns or not len(el):
            return None
        decls = []
        for side in el:
            uri, local = split(side.tag)
            if uri != W or local not in self.SIDES or len(side):
                return None
            if dict(side.attrib) != {"{%s}w" % W: side.get("{%s}w" % W), "{%s}type" % W: "dxa"}:
                return None
            value = side.get("{%s}w" % W) or ""
            css = TW[0](value) if value.isdigit() else None
            if css is None or TW[1](css) != value:
                return None
            decls.append((self.prefix + local, css))
        return decls if len({d[0] for d in decls}) == len(decls) else None

    def dec(self, decls, pr):
        el = etree.SubElement(pr, "{%s}%s" % (W, self.local))
        for prop, css in decls:
            value = TW[1](css)
            if value is not None and value.isdigit():
                side = etree.SubElement(el, "{%s}%s" % (W, prop[len(self.prefix):]))
                side.set("{%s}w" % W, value)
                side.set("{%s}type" % W, "dxa")
        if not len(el):
            pr.remove(el)


COMPLEX = {
    "r": {}, "tr": {}, "sect": {}, "style": {},
    "p": {"tabs": Tabs(), "pBdr": Borders("pBdr", padding=True)},
    "tbl": {"tblBorders": Borders("tblBorders"),
            "tblCellMar": Margins("tblCellMar", "--w-cell-padding-")},
    "tc": {"tcBorders": Borders("tcBorders"), "tcMar": Margins("tcMar", "padding-")},
}
COMPLEX_OWNER = {kind: {prop: local for local, codec in codecs.items() for prop in codec.props}
                 for kind, codecs in COMPLEX.items()}


# ---- encode

def _simple(el, parent_ns, codecs):
    """Declarations for a childless element, or None if it needs JSON."""
    if len(el) or (el.text and el.text.strip()) or el.prefix is None:
        return None
    qname = etree.QName(el)
    uri, local = qname.namespace, qname.localname
    if not NAME.fullmatch(local) or not NAME.fullmatch(el.prefix) or el.nsmap != parent_ns:
        return None
    attrs = {}
    for key, value in el.attrib.items():
        attr_uri, attr = split(key)
        if attr_uri != uri or not NAME.fullmatch(attr):
            return None
        attrs[attr] = value
    decls, used = [], set()
    codec = codecs.get(local) if uri == W else None
    if codec:
        decls, used = codec.enc(attrs)
    rest = [(a, v) for a, v in attrs.items() if a not in used]
    if any(not safe(v) for _a, v in rest):
        return None
    base = "--%s-%s" % (el.prefix, local)
    out = decls + [("%s-%s" % (base, a), v) for a, v in rest]
    return out or [(base, "1")]


def encode_bag(pr, kind, stats, skip=()):
    codecs = CODECS[kind]
    decls = []
    if pr.attrib:
        decls.append(("--w-@", jdump(attrs_json(pr))))
    parent_ns = pr.nsmap
    counts = Counter(c.tag for c in pr)
    seen = Counter()
    for child in pr:
        if any(child is s for s in skip):
            continue
        found = None
        if counts[child.tag] == 1:
            uri, local = split(child.tag)
            cx = COMPLEX[kind].get(local) if uri == W else None
            if cx is not None:
                found = cx.enc(child, parent_ns)
            else:
                found = _simple(child, parent_ns, codecs)
        if found is None:
            seen[child.tag] += 1
            n = seen[child.tag]
            name = "--%s-%s%s" % (child.prefix or "x", etree.QName(child).localname,
                                  "" if n == 1 else "-%d" % n)
            found = [(name, jdump(to_json(child, parent_ns)).replace(";", "\\u003b"))]
            stats.fallback(child)
        elif any(not k.startswith("--") for k, _v in found):
            stats.css += 1
        else:
            stats.custom += 1
        decls.extend(found)
    return ";".join("%s:%s" % d for d in decls)


# ---- decode

def parse_style(style):
    out = []
    for part in (style or "").split(";"):
        if ":" in part:
            key, value = part.split(":", 1)
            out.append((key.strip(), value.strip()))
    return out


def decode_bag(style, kind, pr, scope, warn):
    codecs, owner, cowner = CODECS[kind], OWNER[kind], COMPLEX_OWNER[kind]
    groups, order = {}, []

    def group(key):
        if key not in groups:
            groups[key] = {"css": {}, "attrs": {}}
            order.append(key)
        return groups[key]

    for name, value in parse_style(style):
        if name == "--w-@":
            for key, v in json.loads(value).items():
                pr.set(resolve(key, scope, True), v)
        elif name in owner:
            group((W, owner[name]))["css"][name] = value
        elif name in cowner:
            group(("cx", cowner[name])).setdefault("decls", []).append((name, value))
        elif name.startswith("--") and value.startswith("["):
            group(("json", len(order)))["json"] = json.loads(value)
        elif name.startswith("--"):
            parts = name[2:].split("-")
            if len(parts) not in (2, 3) or parts[0] not in scope:
                warn.append("ignored property %s" % name)
                continue
            g = group((scope[parts[0]], parts[1]))
            if len(parts) == 3:
                g["attrs"][parts[2]] = value
        else:
            warn.append("unsupported CSS property %s" % name)

    for key in order:
        g = groups[key]
        if "json" in g:
            from_json(g["json"], pr, scope)
        elif "decls" in g:
            COMPLEX[kind][key[1]].dec(g["decls"], pr)
        else:
            uri, local = key
            el = etree.SubElement(pr, "{%s}%s" % (uri, local))
            attrs = {}
            if uri == W and local in codecs:
                attrs.update(codecs[local].dec(g["css"]))
            attrs.update(g["attrs"])
            for attr, value in attrs.items():
                el.set("{%s}%s" % (uri, attr), value)


def sort_ppr(ppr):
    """Put w:pPr children in schema order (a no-op for valid documents)."""
    keys, last = [], -1
    for child in ppr:
        uri, local = split(child.tag)
        if uri == W and local in PPR_ORDER:
            last = PPR_ORDER.index(local)
        keys.append(last)
    if keys != sorted(keys):
        for _k, _i, child in sorted(zip(keys, range(len(keys)), list(ppr)),
                                    key=lambda t: t[:2]):
            ppr.append(child)
