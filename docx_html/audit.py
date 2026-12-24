"""What changed between two versions of a Word file, above all in formatting.

    audit(before, after)     both {part name: bytes}; returns a dict of plain values
    baseline(parts)          what each approach loses on its own, without any AI

Paragraphs of the two versions are matched by their text. For every matched
pair the formatting a reader sees is worked out (defaults, styles, list level
and direct settings together) and compared kind by kind: font, size, spacing,
borders ... So it does not matter how a file stores something, only how it
looks. This module shares no code with the converters it checks.
"""
import re
from collections import Counter
from difflib import SequenceMatcher

from lxml import etree

from .numbering import Numbering
from .package import find_rel, main_part, rels_for
from .xmljson import W, parser, split, w

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
W_P, W_R, W_VAL, W_TBL, W_TR, W_TC = w("p"), w("r"), w("val"), w("tbl"), w("tr"), w("tc")
HIDDEN_IN = {"{%s}Fallback" % MC, w("del"), w("moveFrom")}

LABELS = {
    "pStyle": "Paragraph style", "jc": "Alignment", "spacing": "Line and paragraph spacing",
    "letterSpacing": "Letter spacing", "ind": "Indent", "pBdr": "Paragraph border", "shd": "Background colour", "tabs": "Tab stops",
    "list": "List numbering", "keepNext": "Keep with next", "keepLines": "Keep lines together",
    "pageBreakBefore": "Page break before", "contextualSpacing": "Line and paragraph spacing",
    "rFonts": "Font", "sz": "Font size", "color": "Text colour", "b": "Bold", "i": "Italic",
    "u": "Underline", "strike": "Strikethrough", "dstrike": "Strikethrough", "caps": "All caps",
    "smallCaps": "Small caps", "highlight": "Highlight", "vertAlign": "Super/subscript",
    "vanish": "Hidden text", "position": "Raised or lowered text", "bdr": "Text border",
    "outline": "Text effect", "shadow": "Text effect", "emboss": "Text effect", "effect": "Text effect",
    "imprint": "Text effect", "w": "Character width",
    "tblStyle": "Table style", "tblW": "Table width", "tblBorders": "Table borders",
    "tblInd": "Table position", "tblLayout": "Table layout", "tblCellMar": "Cell padding",
    "tblCellSpacing": "Cell spacing", "grid": "Column widths", "tcW": "Column widths",
    "gridSpan": "Merged cells", "vMerge": "Merged cells", "tcBorders": "Cell borders",
    "vAlign": "Vertical alignment in cells", "tcMar": "Cell padding", "trHeight": "Row height",
    "tblHeader": "Repeating heading row", "cantSplit": "Row kept on one page",
    "textDirection": "Text direction", "noWrap": "Cell wrapping",
}
TOGGLE = {"b", "i", "caps", "smallCaps", "strike", "dstrike", "vanish", "outline", "shadow", "emboss",
          "imprint", "keepNext", "keepLines", "pageBreakBefore", "contextualSpacing", "tblHeader",
          "cantSplit", "noWrap"}
# Meant for Word itself or for scripts the text does not use; nothing a reader sees.
SKIP = {"lang", "noProof", "kern", "szCs", "bCs", "iCs", "rStyle", "rPr", "sectPr", "numPr", "outlineLvl",
        "tblLook", "cnfStyle", "rPrChange", "pPrChange", "tblPrChange", "trPrChange", "tcPrChange", "ins",
        "del", "widowControl", "suppressAutoHyphens", "autoSpaceDE", "autoSpaceDN", "adjustRightInd",
        "snapToGrid", "webHidden", "specVanish", "rtl", "cs", "overflowPunct", "tblStyleRowBandSize",
        "tblStyleColBandSize", "gridBefore", "gridAfter", "wBefore", "wAfter", "hideMark"}
THEMED = re.compile(r"theme", re.I)


def _on(el):
    return el.get(W_VAL) not in ("0", "false", "off", "none")


def _flat(bag, fonts):
    """{kind: value} of one property element such as w:pPr or w:rPr."""
    out = {}
    for el in bag if bag is not None else ():
        uri, name = split(el.tag) if isinstance(el.tag, str) else (None, "")
        if uri != W or name in SKIP or name not in LABELS:
            continue
        if name in TOGGLE:
            out[name] = _on(el)
        elif name == "rFonts":
            font = el.get(w("ascii")) or el.get(w("hAnsi"))
            theme = el.get(w("asciiTheme")) or el.get(w("hAnsiTheme"))
            if theme:
                font = fonts.get("major" if theme.startswith("major") else "minor", font)
            if font:
                out[name] = font
        elif name in ("spacing", "ind"):
            for key, value in el.attrib.items():
                key = {"start": "left", "end": "right"}.get(split(key)[1], split(key)[1])
                out["letterSpacing" if name == "spacing" and key == "val" else name + "." + key] = value
        elif len(el):
            sides = []
            for side in el:
                kind = split(side.tag)[1]
                values = {split(k)[1]: v for k, v in side.attrib.items() if not THEMED.search(k)}
                if values.get("val") in ("nil", "none", "clear"):
                    continue
                values.pop("space", None)
                if (values.get("color") or "").lower() in ("auto", "000000"):
                    values.pop("color")
                sides.append(({"start": "left", "end": "right"}.get(kind, kind),
                              tuple(sorted(values.items()))))
            out[name] = tuple(sorted(sides)) or None
        elif name == "shd":
            fill = (el.get(w("fill")) or "auto").upper()
            out[name] = None if fill == "AUTO" else fill
        elif name == "color":
            value = (el.get(W_VAL) or "auto").upper()
            out[name] = None if value in ("AUTO", "000000") else value
        elif name == "vMerge":
            out[name] = el.get(W_VAL) or "continue"
        elif name in ("tcW", "tblW", "tblInd"):
            kind = el.get(w("type")) or "dxa"
            out[name] = None if kind in ("auto", "nil") else (el.get(w("w")), kind)
        elif name in ("jc", "u", "vertAlign", "highlight", "effect", "textDirection", "vAlign"):
            value = {"start": "left", "end": "right"}.get(el.get(W_VAL), el.get(W_VAL))
            default = {"jc": "left", "vertAlign": "baseline", "vAlign": "top", "textDirection": "lrTb"}
            out[name] = None if value in (default.get(name), "none") else value
        elif name in ("trHeight",):
            out[name] = (el.get(W_VAL), el.get(w("hRule")) or "atLeast")
        else:
            out[name] = el.get(W_VAL)
    return out


def _visible(flat):
    """Drop what is the same as saying nothing, and join parts of one kind."""
    out = {}
    for key, value in flat.items():
        if value in (None, False, "", ()):
            continue
        kind, _dot, piece = key.partition(".")
        if kind == "spacing":
            if piece in ("before", "after", "beforeLines", "afterLines") and value == "0":
                continue
            if piece in ("beforeAutospacing", "afterAutospacing") and value in ("0", "false"):
                continue
            if piece == "lineRule" and value == "auto" or piece == "line" and value == "240":
                continue
        if kind in ("ind", "letterSpacing") and value == "0":
            continue
        if piece:
            out.setdefault(kind, []).append((piece, value))
        else:
            out[kind] = value
    return {k: tuple(sorted(v)) if isinstance(v, list) else v for k, v in out.items()}


class _File:
    """One version of the document with its formatting worked out."""

    def __init__(self, parts):
        self.parts, self.doc = parts, main_part(parts)
        self.root = etree.fromstring(parts[self.doc], parser())
        self.body = self.root.find(w("body"))
        self.fonts = self._fonts()
        name = find_rel(parts, self.doc, "/styles")
        styles = etree.fromstring(parts[name], parser()) if name else etree.Element(w("styles"))
        self.styles = {s.get(w("styleId")): s for s in styles.iter(w("style"))}
        self.default = next((i for i, s in self.styles.items() if s.get(w("type")) == "paragraph"
                             and s.get(w("default")) in ("1", "true")), None)
        self.base_p = _flat(styles.find("%s/%s/%s" % (w("docDefaults"), w("pPrDefault"), w("pPr"))), self.fonts)
        self.base_r = _flat(styles.find("%s/%s/%s" % (w("docDefaults"), w("rPrDefault"), w("rPr"))), self.fonts)
        self.numbering = Numbering(parts, self.doc, self.styles)
        self.cache = {}
        self.paragraphs = [p for p in self.body.iter(W_P)
                           if not any(a.tag in HIDDEN_IN for a in p.iterancestors())]
        self.runs = [self._pieces(p) for p in self.paragraphs]
        self.texts = ["".join(t for t, _r in runs) for runs in self.runs]

    def _fonts(self):
        name = find_rel(self.parts, self.doc, "/theme")
        out = {}
        if name:
            root = etree.fromstring(self.parts[name], parser())
            for kind in ("major", "minor"):
                latin = root.find(".//{%s}%sFont/{%s}latin" % (A_NS, kind, A_NS))
                if latin is not None and latin.get("typeface"):
                    out[kind] = latin.get("typeface")
        return out

    def _pieces(self, p):
        """[(text, run)] of the paragraph, without deleted text and shapes."""
        out = []

        def walk(el):
            for child in el:
                if not isinstance(child.tag, str) or child.tag in HIDDEN_IN:
                    continue
                if child.tag == W_R:
                    text = "".join({w("t"): t.text or "", w("tab"): "\t", w("br"): "\n", w("cr"): "\n",
                                    w("noBreakHyphen"): "\u2011"}.get(t.tag, "") for t in child)
                    if text:
                        out.append((text, child))
                elif child.tag not in (w("pPr"), w("drawing"), w("pict")):
                    walk(child)
        walk(p)
        return out

    def _style(self, style, bag):
        key = (style, bag)
        if key not in self.cache:
            out, chain = {}, []
            while style in self.styles and style not in chain:
                chain.append(style)
                based = self.styles[style].find(w("basedOn"))
                style = based.get(W_VAL) if based is not None else None
            for one in reversed(chain):
                out.update(_flat(self.styles[one].find(w(bag)), self.fonts))
            self.cache[key] = out
        return self.cache[key]

    def _style_name(self, style):
        name = self.styles[style].find(w("name")) if style in self.styles else None
        return name.get(W_VAL) if name is not None else style

    def paragraph(self, p):
        ppr = p.find(w("pPr"))
        ref = ppr.find(w("pStyle")) if ppr is not None else None
        style = ref.get(W_VAL) if ref is not None else self.default
        look = {**self.base_p, **self._style(style, "pPr")}
        number = self.numbering.ref(p)
        if number:
            level = self.numbering.nums[number[0]][1][number[1]]
            look.update(_flat(level.find(w("pPr")), self.fonts))
            fmt, text = level.find(w("numFmt")), level.find(w("lvlText"))
            look["list"] = (fmt.get(W_VAL) if fmt is not None else "decimal",
                            text.get(W_VAL) if text is not None else "", number[1])
        look.update(_flat(ppr, self.fonts))
        look = _visible(look)
        look.pop("pStyle", None)
        name = self._style_name(style)
        if name and name.lower() != "normal":
            look["pStyle"] = name
        return look, style

    def run(self, r, style):
        rpr = r.find(w("rPr"))
        ref = rpr.find(w("rStyle")) if rpr is not None else None
        return _visible({**self.base_r, **self._style(style, "rPr"),
                         **(self._style(ref.get(W_VAL), "rPr") if ref is not None else {}),
                         **_flat(rpr, self.fonts)})


def _words(text):
    return re.findall(r"\w+", text.lower())


def _columns(file):
    """For every paragraph the number of its cell in the row, or None outside tables."""
    out = []
    for p in file.paragraphs:
        cell = _near(p, W_TC)
        out.append(None if cell is None else sum(1 for _ in cell.itersiblings(W_TC, preceding=True)))
    return out


def _match(a, b, columns_a, columns_b):
    """Pairs (i, j) of paragraphs that are the same one before and after."""
    pairs = []
    for op, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            pairs += [(i1 + k, j1 + k) for k in range(i2 - i1)]
        elif op == "replace":
            n, m = i2 - i1, j2 - j1
            if n * m > 40000:
                pairs += [(i1 + k, j1 + k) for k in range(min(n, m))]
                continue
            left = [set(_words(t)) for t in a[i1:i2]]
            right = [set(_words(t)) for t in b[j1:j2]]

            def alike(x, y):
                both = len(left[x] | right[y])
                score = len(left[x] & right[y]) / both if both else 0
                if score < 0.2 and columns_a[i1 + x] is not None:     # an amount in the same column
                    score = 0.05 if columns_a[i1 + x] == columns_b[j1 + y] else 0
                elif score < 0.2:           # short texts such as a name
                    score = 0.15 if n == m and x == y and bool(a[i1 + x].strip()) == bool(b[j1 + y].strip()) else 0
                return score
            best = [[0.0] * (m + 1) for _ in range(n + 1)]
            for x in range(n - 1, -1, -1):
                for y in range(m - 1, -1, -1):
                    score = alike(x, y)
                    best[x][y] = max(best[x + 1][y], best[x][y + 1],
                                     best[x + 1][y + 1] + score if score else 0)
            x = y = 0
            while x < n and y < m:
                score = alike(x, y)
                if score and abs(best[x][y] - best[x + 1][y + 1] - score) < 1e-9:
                    pairs.append((i1 + x, j1 + y))
                    x, y = x + 1, y + 1
                elif best[x][y] == best[x + 1][y]:
                    x += 1
                else:
                    y += 1
    return pairs


def _run_looks(file, n, style):
    """[(start, end, look)] over the text of paragraph n."""
    out, at = [], 0
    for text, run in file.runs[n]:
        out.append((at, at + len(text), file.run(run, style)))
        at += len(text)
    return out


def _main_look(looks, kind):
    weight = Counter()
    for start, end, look in looks:
        weight[look.get(kind)] += end - start
    return weight.most_common(1)[0][0] if weight else None


def _say(value):
    if value in (None, "", ()):
        return "none"
    if value is True:
        return "yes"
    if isinstance(value, tuple):
        return ", ".join(" ".join(str(x) for x in v) if isinstance(v, tuple) and v and not isinstance(v[-1], tuple)
                         else str(v[0]) if isinstance(v, tuple) and v else str(v) for v in value)
    return str(value)


def _near(el, tag):
    return next((a for a in el.iterancestors() if a.tag == tag), None)


def inventory(file):
    """How many of each thing the document holds."""
    body = file.body

    def count(*tags):
        return sum(1 for el in body.iter(*tags) if not any(a.tag == "{%s}Fallback" % MC
                                                           for a in el.iterancestors()))
    fields = sum(1 for f in body.iter(w("fldChar")) if f.get(w("fldCharType")) == "begin")
    marks = sum(1 for b in body.iter(w("bookmarkStart")) if b.get(w("name")) != "_GoBack")
    return [("Paragraphs", len(file.paragraphs)), ("Tables", count(W_TBL)), ("Table rows", count(W_TR)),
            ("Pictures", count("{%s}blip" % A_NS, "{urn:schemas-microsoft-com:vml}imagedata")),
            ("Text boxes", count(w("txbxContent"))), ("Links", count(w("hyperlink"))),
            ("Footnotes", count(w("footnoteReference"))), ("Endnotes", count(w("endnoteReference"))),
            ("Comments", count(w("commentReference"))), ("Bookmarks", marks),
            ("Fields (page numbers, references ...)", fields + count(w("fldSimple"))),
            ("Content controls", count(w("sdt"))), ("Tracked changes", count(w("ins"), w("del"))),
            ("Equations", count("{%s}oMath" % MATH)), ("Sections", count(w("sectPr")))]


def _frames(parts):
    """[(kind, text)] of headers, footers and notes."""
    out = []
    for _id, kind, name in rels_for(parts, main_part(parts)):
        kind = kind.rsplit("/", 1)[-1]
        if kind in ("header", "footer", "footnotes", "endnotes") and name in parts:
            root = etree.fromstring(parts[name], parser())
            text = " ".join("".join(t.text or "" for t in p.iter(w("t"))) for p in root.iter(W_P))
            out.append((kind, " ".join(text.split())))
    return out


DETAIL = re.compile(r"""[$\u20ac\u00a3\u20b9]\s?\d[\d,.]*\d|[$\u20ac\u00a3\u20b9]\s?\d            # amounts
    |\d{1,4}[/.-]\d{1,2}[/.-]\d{1,4}                                                              # dates
    |(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2}(?:,\s*\d{4})?
    |\d+(?:\.\d+)?\s?%|\d+\s(?:business\s|calendar\s)?(?:days?|weeks?|months?|years?|hours?)\b    # terms
    |[\w.+-]+@[\w-]+\.[\w.-]*\w                                                                   # e-mail
    |[A-Z][\w&'\u2019-]+(?:\s+(?:of\s+|and\s+|&\s+)?[A-Z][\w&'\u2019-]+)+                         # names
    """, re.X)


def leftovers(pairs, a, b, after):
    """Names, dates and amounts that were replaced in one place but are still in another."""
    gone = Counter()
    for i, j in pairs:
        if a.texts[i] != b.texts[j]:
            for found in DETAIL.findall(a.texts[i]):
                if found not in b.texts[j]:
                    gone[found] += 1
    out = []
    places = [("paragraph", t) for t in b.texts] + _frames(after)
    for text in gone:
        where = [(kind, t) for kind, t in places if re.search(r"(?<!\w)%s(?!\w)" % re.escape(text), t)]
        if where:
            out.append({"text": text, "places": len(where), "where": where[0][0], "sample": where[0][1][:100]})
    return out


def audit(before, after, limit=60):
    a, b = _File(before), _File(after)
    pairs = _match(a.texts, b.texts, _columns(a), _columns(b))
    kept, total, kinds, lost = 0, 0, Counter(), []
    seen_tables, tables = set(), {}

    def compare(old, new, where, only=None):
        nonlocal kept, total
        names = {}
        for kind in set(old) | set(new):
            names.setdefault(LABELS[kind], []).append(kind)
        for label, group in sorted(names.items()):
            total += 1
            wrong = [k for k in group if old.get(k) != new.get(k)]
            if not wrong:
                kept += 1
                continue
            kinds[label] += 1
            if len(lost) < limit:
                lost.append({"where": where, "what": label, "before": _say(old.get(wrong[0])),
                             "after": _say(new.get(wrong[0]))})

    changed = 0
    for i, j in pairs:
        p, q = a.paragraphs[i], b.paragraphs[j]
        same = a.texts[i] == b.texts[j]
        changed += not same
        where = (b.texts[j].strip() or "(empty paragraph)")[:70]
        old, style_a = a.paragraph(p)
        new, style_b = b.paragraph(q)
        compare(old, new, where)
        looks_a, looks_b = _run_looks(a, i, style_a), _run_looks(b, j, style_b)
        run_kinds = {k for _s, _e, look in looks_a + looks_b for k in look}
        old, new = {}, {}
        for kind in run_kinds:
            x, y = _main_look(looks_a, kind), _main_look(looks_b, kind)
            if same:                        # the same text: every character must match
                for start, end, look in looks_a:
                    for s, e, other in looks_b:
                        if s < end and e > start and look.get(kind) != other.get(kind):
                            x, y = look.get(kind), other.get(kind)
                            break
                    else:
                        continue
                    break
                else:
                    x = y = x or next(l[kind] for _s, _e, l in looks_a + looks_b if kind in l)
            old[kind], new[kind] = x, y
        if not same:                        # words that only part of a changed text has
            old = {k: v for k, v in old.items() if v is not None or new[k] is not None}
            new = {k: new[k] for k in old}
        compare({k: v for k, v in old.items() if v is not None},
                {k: v for k, v in new.items() if v is not None}, where)
        cell_a, cell_b = _near(p, W_TC), _near(q, W_TC)
        if cell_a is None or cell_b is None:
            continue
        for x, y, bag in ((cell_a, cell_b, "tcPr"), (_near(p, W_TR), _near(q, W_TR), "trPr"),
                          (_near(p, W_TBL), _near(q, W_TBL), "tblPr")):
            if x in seen_tables:
                continue
            seen_tables.add(x)
            old, new = _flat(x.find(w(bag)), a.fonts), _flat(y.find(w(bag)), b.fonts)
            if bag == "tblPr":
                tables[x] = y
                for look, table in ((old, x), (new, y)):
                    grid = table.find(w("tblGrid"))
                    look["grid"] = tuple(g.get(w("w")) or "" for g in grid) if grid is not None else None
            compare(_visible(old), _visible(new), "Table: " + where if bag == "tblPr" else "Table cell: " + where)

    def pages(file):
        out = []
        for sect in file.body.iter(w("sectPr")):
            out.append({split(c.tag)[1]: tuple(sorted((split(k)[1], v) for k, v in c.attrib.items()
                                                      if not split(k)[1].startswith("rsid")))
                        for c in sect if split(c.tag)[1] in ("pgSz", "pgMar", "cols", "titlePg", "type",
                                                             "pgBorders", "pgNumType")})
        return out
    pages_a, pages_b = pages(a), pages(b)
    frames_a, frames_b = _frames(before), _frames(after)
    return {
        "score": round(100 * kept / total, 1) if total else 100.0,
        "kept": kept, "total": total,
        "kinds": kinds.most_common(), "lost": lost, "lost_count": total - kept,
        "matched": len(pairs), "changed": changed,
        "removed": len(a.paragraphs) - len(pairs), "added": len(b.paragraphs) - len(pairs),
        "inventory": [{"name": n, "before": x, "after": y}
                      for (n, x), (_n, y) in zip(inventory(a), inventory(b)) if x or y],
        "page_setup": "same" if pages_a == pages_b else "changed",
        "frames": [{"kind": k, "text": t, "same": n < len(frames_b) and frames_b[n][1] == t}
                   for n, (k, t) in enumerate(frames_a) if t],
        "leftovers": leftovers(pairs, a, b, after),
    }


def baseline(parts, sample=200):
    """Each approach without any AI, so that what it loses is the approach's own doing.

    Plain HTML: the document is converted and converted back. Edit by IDs: every
    editable paragraph (at most `sample`) is replaced with exactly what the
    model is shown for it, the worst that an unchanged answer can do."""
    from time import perf_counter

    from .edits import WholeDocument, read_items
    from .plain import docx_to_plain_html, plain_html_to_docx

    start = perf_counter()
    html, notes = docx_to_plain_html(parts)
    middle = perf_counter()
    back, warnings = plain_html_to_docx(html, parts)
    end = perf_counter()
    out = {"plain": {"convert_ms": 1000 * (middle - start), "build_ms": 1000 * (end - middle),
                     "notes": notes + warnings, **audit(parts, back)}}

    start = perf_counter()
    doc = WholeDocument(parts)
    doc.view()
    middle = perf_counter()
    editor, edits = doc.body, []
    from .edits import _shared
    for name, el in list(editor.blocks.items()):
        if el.tag == W_P and el not in editor.locked and len(edits) < sample:
            items = read_items(el)
            tag, css = editor._tag(el), editor._block_html(el, {}, set())
            style = re.search(r' style="[^"]*"', css[:css.index(">")])
            edits.append({"action": "replace", "id": name, "html": "<%s%s>%s</%s>" % (
                tag, style.group(0) if style else "",
                editor._inline_html(name, items, _shared(items), set()), tag)})
    results = editor.apply(edits)
    end = perf_counter()
    out["ids"] = {"convert_ms": 1000 * (middle - start), "build_ms": 1000 * (end - middle),
                  "rewritten": len(edits),
                  "notes": sorted({r["error"] for r in results if not r["ok"]}
                                  | {m for r in results for m in r.get("warnings", ())}),
                  **audit(parts, editor.save())}
    return out
