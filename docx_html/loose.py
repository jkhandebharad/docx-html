"""Helpers for HTML written by a person or a language model rather than by us.

    clean_model_output(html, warn)   drop code fences and remarks around the HTML
    apply_style_blocks(page)         copy <style> rules onto the elements they select
    Numbering(parts, name)           add list definitions to word/numbering.xml
"""
import re
from copy import deepcopy

from lxml import etree

from .xmljson import W, parser, w

BLOCK_START = r"(?:!doctype|html|body|head|p|div|h[1-6]|table|ul|ol|section|article|header|main|style)\b"
REMARK = re.compile(r"(?i)^(sure|here|certainly|okay|ok|below|of course|absolutely|i['\u2019]ve|i have)\b")


def _sample(text):
    text = " ".join(text.split())
    return text if len(text) <= 60 else text[:57] + "..."


def clean_model_output(html, warn):
    """A model often wraps its HTML in a code fence or adds a sentence before
    or after it. Those are not part of the document."""
    if isinstance(html, bytes):
        html = html.decode("utf-8", "replace")
    fenced = re.search(r"```[A-Za-z]*[ \t]*\r?\n(.*?)(?:```|\Z)", html, re.S)
    if fenced and "<" in fenced.group(1):
        outside = (html[:fenced.start()] + html[fenced.end():]).strip()
        if outside:
            warn.append("left out the text around the code fence: \"%s\"" % _sample(outside))
        html = fenced.group(1)
    lead = re.match(r"\s*([^<]+?)\s*<(%s)" % BLOCK_START, html, re.I)
    if lead:
        text, tag = lead.group(1), lead.group(2).lower()
        if tag in ("!doctype", "html", "body", "head") or text.rstrip().endswith(":") \
                or REMARK.match(text.strip()):
            warn.append("left out a remark before the HTML: \"%s\"" % _sample(text))
            html = html[lead.start(2) - 1:]
    tail = re.search(r"(?i)</(?:html|body)\s*>\s*([^<>]*\S)\s*$", html)
    if tail:
        warn.append("left out a remark after the HTML: \"%s\"" % _sample(tail.group(1)))
        html = html[:tail.start(1)]
    return html


# ---------------------------------------------------------------- <style> blocks

COMPOUND = re.compile(r"([A-Za-z][\w-]*|\*)?((?:[.#][\w-]+)*)")


def _rules(css):
    """(selector text, declarations) for every plain rule; @rules are skipped."""
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
    out, at = [], 0
    while True:
        open_ = css.find("{", at)
        if open_ < 0:
            return out
        depth, close = 1, open_ + 1
        while close < len(css) and depth:
            depth += {"{": 1, "}": -1}.get(css[close], 0)
            close += 1
        selector = css[at:open_].strip()
        if selector and not selector.startswith("@"):
            out.append((selector, css[open_ + 1:close - 1].strip()))
        at = close


def _compound(text):
    m = COMPOUND.fullmatch(text)
    if not m or not text:
        return None
    tag = (m.group(1) or "*").lower()
    names = re.findall(r"([.#])([\w-]+)", m.group(2))
    return (None if tag == "*" else tag,
            {n for kind, n in names if kind == "."},
            next((n for kind, n in names if kind == "#"), None))


def _matches(el, compound, local):
    tag, classes, ident = compound
    return ((tag is None or local(el) == tag)
            and classes <= set((el.get("class") or "").split())
            and (ident is None or el.get("id") == ident))


def apply_style_blocks(page, local):
    """Write the rules of the page's own <style> blocks into style attributes,
    so the converter only has to read inline CSS. Returns the class names the
    rules use (they are CSS classes, not Word styles). Handles tag, .class,
    #id and descendant selectors; anything fancier is skipped."""
    sheets = [el for el in page.iter() if local(el) == "style"
              and "docx-styles" not in (el.get("class") or "").split()]
    texts = ["".join(el.itertext()) for el in sheets]
    if not texts or any(".docx-section{" in t for t in texts):
        return set()
    rules, names = [], set()
    for text in texts:
        for selector, body in _rules(text):
            for one in selector.split(","):
                chain = [_compound(c) for c in re.split(r"\s*>\s*|\s+", one.strip()) if c]
                if not chain or any(c is None for c in chain):
                    continue
                weight = (sum(1 for c in chain if c[2]), sum(len(c[1]) for c in chain),
                          sum(1 for c in chain if c[0]))
                rules.append((weight, len(rules), chain, body))
                for c in chain:
                    names |= c[1]
    for el in page.iter():
        if not local(el):
            continue
        found = []
        for weight, order, chain, body in rules:
            if not _matches(el, chain[-1], local):
                continue
            rest, above = list(chain[:-1]), el.getparent()
            while rest and above is not None:
                if _matches(above, rest[-1], local):
                    rest.pop()
                above = above.getparent()
            if not rest:
                found.append((weight, order, body))
        if found:
            css = ";".join(body.rstrip(";") for _w, _o, body in sorted(found))
            el.set("style", css + ";" + (el.get("style") or ""))
    return names


# ---------------------------------------------------------------- list definitions

NUMBERING_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
OL_TYPES = {"1": "decimal", "a": "lowerLetter", "A": "upperLetter", "i": "lowerRoman",
            "I": "upperRoman", "decimal": "decimal", "lower-alpha": "lowerLetter",
            "lower-latin": "lowerLetter", "upper-alpha": "upperLetter",
            "upper-latin": "upperLetter", "lower-roman": "lowerRoman",
            "upper-roman": "upperRoman"}


def _el(parent, name, **attrs):
    el = etree.SubElement(parent, w(name))
    for key, value in attrs.items():
        el.set(w(key), value)
    return el


def _level(parent, level, fmt, text, start="1"):
    lvl = _el(parent, "lvl", ilvl=str(level))
    _el(lvl, "start", val=start)
    _el(lvl, "numFmt", val=fmt)
    _el(lvl, "lvlText", val=text)
    _el(lvl, "lvlJc", val="left")
    _el(_el(lvl, "pPr"), "ind", left=str(720 * (level + 1)), hanging="360")
    return lvl


class Numbering:
    """The template's list definitions, plus the ones the HTML needs."""

    def __init__(self, parts, name):
        self.parts, self.name = parts, name
        self.root = etree.fromstring(parts[name], parser()) if name else None
        self.created = self.changed = False
        self.ids, self.first, self.abstract, self.own = set(), {}, {}, {}
        if self.root is not None:
            formats = {}
            for abstract in self.root.iter(w("abstractNum")):
                fmt = abstract.find("%s/%s" % (w("lvl"), w("numFmt")))
                formats[abstract.get(w("abstractNumId"))] = fmt.get(w("val")) if fmt is not None else ""
            for num in self.root.iter(w("num")):
                ref = num.find(w("abstractNumId"))
                target = ref.get(w("val")) if ref is not None else None
                kind = "ul" if formats.get(target, "") == "bullet" else "ol"
                self.ids.add(num.get(w("numId")))
                self.first.setdefault(kind, num.get(w("numId")))
                self.abstract.setdefault(kind, target)

    def _next(self, tag, attr):
        used = [int(el.get(w(attr))) for el in self.root.iter(w(tag))
                if (el.get(w(attr)) or "").isdigit()]
        return str(max(used, default=0) + 1)

    def _abstract(self, kind):
        """The definition for new lists. Word counts lists that share a definition
        together, so new ones get a copy: they must not renumber existing lists."""
        if kind in self.own:
            return self.own[kind]
        if self.root is None:
            self.root = etree.Element(w("numbering"), nsmap={"w": W})
            self.created = True
        ident = self._next("abstractNum", "abstractNumId")
        source = next((a for a in self.root.iter(w("abstractNum")) if kind in self.abstract
                       and a.get(w("abstractNumId")) == self.abstract[kind]), None)
        copied = source is not None and source.find(w("lvl")) is not None
        abstract = deepcopy(source) if copied else etree.Element(w("abstractNum"))
        abstract.tail = None
        abstract.set(w("abstractNumId"), ident)
        if copied:                          # what ties the original to styles and to Word's own ids
            for tag in ("nsid", "tmpl", "name", "styleLink", "numStyleLink", "pStyle"):
                for el in list(abstract.iter(w(tag))):
                    el.getparent().remove(el)
        else:
            _el(abstract, "multiLevelType", val="hybridMultilevel")
        for level in range(0 if copied else 9):
            if kind == "ul":
                _level(abstract, level, "bullet", "\u2022o\u25aa"[level % 3])
            else:
                _level(abstract, level, ("decimal", "lowerLetter", "lowerRoman")[level % 3],
                       "%%%d." % (level + 1))
        first_num = self.root.find(w("num"))
        if first_num is not None:
            first_num.addprevious(abstract)
        else:
            self.root.append(abstract)
        self.own[kind] = ident
        self.changed = True
        return ident

    def number(self, kind):
        """A new list of this kind; returns its numId."""
        abstract = self._abstract(kind)
        ident = self._next("num", "numId")
        num = etree.Element(w("num"))
        num.set(w("numId"), ident)
        _el(num, "abstractNumId", val=abstract)
        last = None
        for child in self.root:
            if child.tag in (w("abstractNum"), w("num")):
                last = child
        if last is not None:
            last.addnext(num)
        else:
            self.root.append(num)
        self.ids.add(ident)
        self.first.setdefault(kind, ident)
        self.changed = True
        return ident

    def bullets(self):
        return self.first.get("ul") or self.number("ul")

    def override(self, ident, level, start="1", fmt=None):
        """Make this level of list `ident` start at `start`, numbered as `fmt`."""
        num = next((n for n in self.root.iter(w("num")) if n.get(w("numId")) == ident), None)
        if num is None:
            return
        for old in num.findall(w("lvlOverride")):
            if old.get(w("ilvl")) == str(level):
                num.remove(old)
        over = etree.Element(w("lvlOverride"))
        over.set(w("ilvl"), str(level))
        _el(over, "startOverride", val=start)
        if fmt:
            _level(over, level, fmt, "%%%d." % (level + 1), start)
        after = num.find(w("abstractNumId"))
        for other in num.findall(w("lvlOverride")):
            if int(other.get(w("ilvl")) or 0) < level:
                after = other
        after.addnext(over)
        self.changed = True

    def ensure(self, ident, level, kind):
        """Define this level of list `ident` if the template's list stops above it."""
        num = next((n for n in self.root.iter(w("num")) if n.get(w("numId")) == ident), None)
        if num is None:
            return
        ref = num.find(w("abstractNumId"))
        base = next((a for a in self.root.iter(w("abstractNum")) if ref is not None
                     and a.get(w("abstractNumId")) == ref.get(w("val"))), None)
        overrides = num.findall(w("lvlOverride"))
        levels = [] if base is None else base.findall(w("lvl"))
        levels += [o.find(w("lvl")) for o in overrides if o.find(w("lvl")) is not None]
        if base is None or base.find(w("numStyleLink")) is not None \
                or any(lvl.get(w("ilvl")) == str(level) for lvl in levels):
            return
        over = next((o for o in overrides if o.get(w("ilvl")) == str(level)), None)
        start = "1"
        if over is None:
            over = etree.Element(w("lvlOverride"))
            over.set(w("ilvl"), str(level))
            after = ref
            for other in overrides:
                if int(other.get(w("ilvl")) or 0) < level:
                    after = other
            after.addnext(over)
        elif over.find(w("startOverride")) is not None:
            start = over.find(w("startOverride")).get(w("val"))
        if kind == "ul":
            _level(over, level, "bullet", "\u2022o\u25aa"[level % 3])
        else:
            _level(over, level, ("decimal", "lowerLetter", "lowerRoman")[level % 3],
                   "%%%d." % (level + 1), start)
        self.changed = True

    def save(self, doc_dir, rels, add_override):
        if not self.changed:
            return
        if self.created:
            self.name = (doc_dir + "/" if doc_dir else "") + "numbering.xml"
            rels.add("numbering", "numbering.xml")
            add_override("/" + self.name, NUMBERING_TYPE)
        self.parts[self.name] = etree.tostring(self.root, xml_declaration=True,
                                               encoding="UTF-8", standalone=True)
