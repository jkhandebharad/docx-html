"""The visible numbers of list paragraphs ("2.1", "(a)", a bullet).

Word stores only a reference to a list definition and computes the number when
it draws the page. This does the same, so that "see clause 2.1" can be matched
to the paragraph it means.
"""
import re

from lxml import etree

from .package import find_rel
from .xmljson import parser, w

W_P, W_VAL = w("p"), w("val")


def _val(el, tag, default=None):
    child = el.find(w(tag)) if el is not None else None
    return child.get(W_VAL, default) if child is not None else default


def _int(text, default=0):
    try:
        return int(text)
    except (TypeError, ValueError):
        return default


def _letters(n):
    return chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1) if n > 0 else ""


def _roman(n):
    out = ""
    for value, mark in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                        (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        while n >= value:
            out, n = out + mark, n - value
    return out


FORMATS = {"lowerLetter": _letters, "upperLetter": lambda n: _letters(n).upper(),
           "lowerRoman": _roman, "upperRoman": lambda n: _roman(n).upper(),
           "decimalZero": lambda n: "%02d" % n, "none": lambda n: ""}


class Numbering:
    def __init__(self, parts, doc, styles):
        """styles: {style id: w:style element}"""
        self.styles = styles
        self.default = next((i for i, s in styles.items() if s.get(w("type")) == "paragraph"
                             and s.get(w("default")) in ("1", "true")), None)
        self.nums, self.levels, self.starts = {}, {}, {}
        name = find_rel(parts, doc, "/numbering")
        if not name:
            return
        root = etree.fromstring(parts[name], parser())
        for abstract in root.iter(w("abstractNum")):
            self.levels[abstract.get(w("abstractNumId"))] = {
                _int(lvl.get(w("ilvl"))): lvl for lvl in abstract.findall(w("lvl"))}
        for num in root.iter(w("num")):
            number, base = num.get(w("numId")), _val(num, "abstractNumId")
            changed = {}
            for override in num.findall(w("lvlOverride")):
                level = _int(override.get(w("ilvl")))
                if override.find(w("lvl")) is not None:
                    changed[level] = override.find(w("lvl"))
                if override.find(w("startOverride")) is not None:
                    self.starts.setdefault(number, {})[level] = _int(_val(override, "startOverride"), 1)
            self.nums[number] = (base, {**self.levels.get(base, {}), **changed})

    def ref(self, p):
        """(numId, level) of a paragraph, set directly or through its style; or None."""
        ppr = p.find(w("pPr"))
        num = ppr.find(w("numPr")) if ppr is not None else None
        number, level = _val(num, "numId"), _val(num, "ilvl")
        style_id, seen = _val(ppr, "pStyle", self.default), set()
        while number is None and style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            style = self.styles[style_id]
            num = style.find("%s/%s" % (w("pPr"), w("numPr")))
            number = _val(num, "numId")
            level = level if level is not None else _val(num, "ilvl")
            if number is not None and level is None:
                level = next((str(i) for i, lvl in self.nums.get(number, (None, {}))[1].items()
                              if _val(lvl, "pStyle") == style_id), None)
            style_id = _val(style, "basedOn")
        if number is None or number not in self.nums:
            return None                     # numId 0 means "no list" and is never defined
        level = _int(level)
        return (number, level) if level in self.nums[number][1] else None

    def labels(self, root):
        """{paragraph element: "2.1"} for every list paragraph below root."""
        counters, started, out = {}, set(), {}
        for p in root.iter(W_P):
            ref = self.ref(p)
            if ref is None:
                continue
            number, level = ref
            base, levels = self.nums[number]
            count = counters.setdefault(base, {})
            if number not in started:
                started.add(number)
                for i in self.starts.get(number, {}):
                    count.pop(i, None)

            def start(i):
                return self.starts.get(number, {}).get(i, _int(_val(levels.get(i), "start"), 1))

            count[level] = count[level] + 1 if level in count else start(level)
            for deeper in [i for i in count if i > level]:
                if _val(levels.get(deeper), "lvlRestart") != "0":
                    del count[deeper]
            lvl = levels[level]
            if _val(lvl, "numFmt") == "bullet":
                out[p] = "\u2022"
                continue
            legal = lvl.find(w("isLgl")) is not None

            def piece(match):
                i = int(match.group(1)) - 1
                n = count.setdefault(i, start(i))
                fmt = "decimal" if legal and i != level else _val(levels.get(i), "numFmt", "decimal")
                return FORMATS.get(fmt, str)(n)

            label = re.sub(r"%([1-9])", piece, _val(lvl, "lvlText", "") or "").strip()
            if label:
                out[p] = label
        return out
