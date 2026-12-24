"""Edit by IDs: change single paragraphs of a Word file and leave the rest alone.

    doc = Editor(read_docx("contract.docx"))
    doc.outline()                 headings with their ids, to pick a section
    doc.find("30 days")           blocks that contain a text
    doc.view(section="b240")      compact HTML of one section, for a language model
    doc.apply(edits)              check the edits and apply them; one result per edit
    write_docx(doc.save(), "new.docx")

Every paragraph and table gets an id in document order (b1, b2 ...; paragraphs
in table b3 are b3.1, b3.2 ...). The ids live only in this object. An edit
names an id, and only that block is changed in the original document.xml, so
everything else keeps its exact XML: this mode never rebuilds the document.

Things HTML cannot express (footnote marks, fields, pictures, shapes ...) are
shown as <img id="b7.k1" alt="footnote">. A replacement must keep them, and the
original XML is put back in their place. Bookmarks and comment marks are not
shown; they are moved along with the text they belong to.
"""
import hashlib
import json
import posixpath
import re
from copy import deepcopy
from difflib import SequenceMatcher
from html import escape, unescape

import lxml.html
from lxml import etree

from .css import HEX6, HIGHLIGHT, Stats, _font_to, encode_bag, parse_style, sort_ppr
from .loose import OL_TYPES
from .numbering import Numbering, _val
from .package import find_rel, main_part, rels_for
from .plain import (BLOCK, MATH, OBJECT_TAGS, RPR_ORDER, _Builder, _finish, _Rels, _serialize, _sort,
                    _targets, dress_table)
from .styles_css import styles_css, theme_css
from .to_docx import Ctx, add_t, dec_blocks, local
from .plain import MC
from .xmljson import R, W, jdump, parser, scope_of, split, w

W_P, W_R, W_T, W_TBL, W_TR, W_TC = w("p"), w("r"), w("t"), w("tbl"), w("tr"), w("tc")
W_PPR, W_RPR, W_VAL, W_NUMPR, W_PSTYLE = w("pPr"), w("rPr"), w("val"), w("numPr"), w("pStyle")
W_SECTPR, W_LINK, W_FLDCHAR, KEEP = w("sectPr"), w("hyperlink"), w("fldChar"), w("docxKeep")
RID = "{%s}id" % R
W_TXBX, CHOICE, FALLBACK = w("txbxContent"), "{%s}Choice" % MC, "{%s}Fallback" % MC
BOXED = w("docxBoxed")            # the id of a block inside a text box; never saved
WRAPPERS = {w("sdt"), w("sdtContent"), w("customXml")}
TRACKED = {w(t) for t in ("ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange",
                          "tblPrChange", "trPrChange", "tcPrChange", "sectPrChange", "cellIns",
                          "cellDel", "cellMerge", "numberingChange")}
RANGES = {w(a + b): (a, b) for a in ("bookmark", "commentRange", "perm", "moveFromRange",
                                     "moveToRange") for b in ("Start", "End")}
NOISE = {w("proofErr"), w("lastRenderedPageBreak")}
LABELS = {w("footnoteReference"): "footnote", w("endnoteReference"): "endnote",
          w("drawing"): "picture", w("sdt"): "content control", w("fldSimple"): "field",
          w("sym"): "symbol", w("noBreakHyphen"): "non-breaking hyphen",
          w("softHyphen"): "soft hyphen", W_LINK: "link",
          w("ins"): "inserted", w("del"): "deleted",
          w("footnoteRef"): "note number", w("endnoteRef"): "note number"}
NOTES = {w("footnote"): w("footnoteReference"), w("endnote"): w("endnoteReference")}
W_NOTE, W_MARK, NEW_NOTE = w("footnote"), w("footnoteReference"), "new-note-"
SEPARATORS = "".join('<w:footnote w:type="%s" w:id="%d"><w:p><w:r><w:%s/></w:r></w:p></w:footnote>' % (kind, n, kind)
                     for n, kind in ((-1, "separator"), (0, "continuationSeparator")))
HEADINGS = {"h1", "h2", "h3", "h4", "h5", "h6"}
OUR_CLASSES = {"docx-tab", "page-break"}
OBJECT_CHAR = "\ufffc"            # stands for a kept item in the text of a paragraph
ACTIONS = ("replace", "insert_after", "insert_before", "delete")
ROW_ACTIONS = ("insert_row_after", "insert_row_before", "delete_row")
REPLACE_ALL = "replace_all"

LIMITS = """\
- These cannot be made here: footnotes, endnotes, a table of contents, page numbers, landscape
  pages, margins or other page setup, text columns, new text boxes or shapes, and
  pictures from a web address. Never imitate them with ordinary text. Leave them out,
  do the rest of the request, and tell the user what has to be added in Word.
- To put things side by side use a table without borders, never float or columns.
"""

INSTRUCTIONS = """\
You are given part of a Word document as HTML. Every block has an id.
Answer with JSON only, listing just the blocks that must change:

{"doc": "<the data-doc value>", "edits": [
  {"action": "replace", "id": "b2", "html": "<p>New text of the paragraph</p>"},
  {"action": "insert_after", "id": "b3", "html": "<p>A new paragraph</p>"},
  {"action": "delete", "id": "b9"},
  {"action": "replace_all", "find": "Jane Roe", "with": "Mary Major"}
]}

- "replace" needs exactly one paragraph and changes one paragraph. Return its
  whole text. To add paragraphs use "insert_after" or "insert_before".
- "replace_all" changes a text in every place of the document, headers and
  footers included, and keeps the formatting of each place. Use it for a name,
  date or amount that changes wherever it occurs, instead of replacing every
  paragraph. "find" and "with" are plain text without tags (14<sup>th</sup> is
  14th). Only whole words in the same upper and lower case match, so give one
  edit per spelling (JANE ROE, Jane Roe). It is applied before all other edits:
  a paragraph you also replace needs the new text in its html.
- To change a table, replace the paragraphs inside its cells (b5.1, b5.2 ...).
- To add a table row, name any paragraph in the row it should look like and give
  one text per cell: {"action": "insert_row_after", "id": "b5.3", "cells":
  ["<p>Travel</p>", "<p>$40</p>"]}. "insert_row_before" and "delete_row" (no
  cells) work the same way.
- <header> and <footer> blocks (ids such as h1-b1) are changed like any other.
- The paragraphs in a <div data-box="..."> are the text of the text box that this
  <img id="..."> stands for. Change them by their own ids, like any paragraph.
- Keep every <img id="..."> of a paragraph you replace, unchanged, exactly once.
- A class such as f1 is only a short name for formatting that many paragraphs
  have; <style> says what it stands for.
- Use only classes that already appear in the document. Do not write ids on
  new paragraphs.
- data-num is the number Word shows. It is computed; never type it in the text.
- A new <p> is formatted (and numbered) like the paragraph it is placed next
  to. To copy another paragraph's formatting add "like": "<id>".
- Blocks with data-locked cannot be changed.
- Only if the user wants to see the change as a tracked change (redline), mark
  it: <p>within <del>30</del><ins>45</ins> days</p>. Otherwise write just the
  new text.
- A <div data-note="footnote 2"> holds the text of the footnote whose number is the
  <img alt="footnote 2">. Change its paragraphs by their own ids, like any other.
- To add a footnote write <footnote>its text</footnote> in the paragraph, right where
  the number belongs: <p>Notice was served.<footnote>See <i>Doe v. Roe</i>.</footnote></p>
  Word numbers it; never type the number. It works in the body and its tables only.
  A footnote cannot be removed without deleting its whole paragraph.
""" + LIMITS.replace("footnotes, endnotes", "new endnotes")


class EditError(ValueError):
    """An edit that cannot be applied; the message says why."""


# ============================================================ paragraph content as a flat list

class Item:
    """A piece of a paragraph: text, a kept thing, or an invisible mark."""

    def __init__(self, kind, text="", rpr=None, link=None, nodes=(), end=False, label="", id=None,
                 change=None):
        self.kind, self.text, self.rpr, self.link = kind, text, rpr, link
        self.change = change                # the w:ins / w:del a new text belongs to
        self.nodes, self.end, self.label, self.id = list(nodes), end, label, id


def _on(el):
    return el.get(W_VAL) not in ("0", "false", "off")


def look(rpr):
    """The visible formatting of a run, as plain values."""
    out = {}
    if rpr is None:
        return out
    for el in rpr:
        uri, name = split(el.tag)
        value = el.get(W_VAL)
        if uri != W:
            continue
        if name in ("b", "i", "caps"):
            out[name] = _on(el)
        elif name == "strike" and _on(el):
            out[name] = True
        elif name == "u" and value not in (None, "none"):
            out[name] = True
        elif name == "vertAlign" and value in ("superscript", "subscript"):
            out[name] = value
        elif name == "color" and HEX6.fullmatch(value or ""):
            out[name] = value.upper()
        elif name == "sz" and (value or "").isdigit():
            out[name] = value
        elif name == "highlight" and HIGHLIGHT[0](value):
            out[name] = value
        elif name == "rFonts" and _font_to(el.get(w("ascii")) or ""):
            out["font"] = el.get(w("ascii"))
        elif name == "rStyle" and value:
            out["style"] = value
    return out


# What look() can see; new text with anything else is never taken for old text.
SEEN = {w(t) for t in ("rStyle", "b", "bCs", "i", "iCs", "caps", "strike", "u", "vertAlign", "color",
                       "sz", "szCs", "highlight", "rFonts", "docxUnset")}
# Formatting that is shown once, on the paragraph, for most of its text.
SHARED = {"color": "color", "sz": "sz", "font": "rFonts", "caps": "caps"}
CSS_NAME = {"color": "color", "sz": "font-size", "font": "font-family", "caps": "text-transform"}
UNSET = w("docxUnset")
MARKUP = ["rStyle", "b", "bCs", "i", "iCs", "u", "strike", "dstrike", "vertAlign", "highlight"]


def _css(seen):
    out = []
    if "color" in seen:
        out.append("color:#" + seen["color"])
    if "sz" in seen:
        out.append("font-size:%.10gpt" % (int(seen["sz"]) / 2))
    if "font" in seen:
        out.append("font-family:" + seen["font"])
    if "caps" in seen:
        out.append("text-transform:" + ("uppercase" if seen["caps"] else "none"))
    if "highlight" in seen:
        out.append("background-color:" + HIGHLIGHT[0](seen["highlight"]))
    if seen.get("b") is False:
        out.append("font-weight:normal")
    if seen.get("i") is False:
        out.append("font-style:normal")
    return out


def _label(el):
    if el.tag in LABELS:
        return LABELS[el.tag]
    if split(el.tag)[0] == MATH:
        return "equation"
    return "shape" if el.tag in OBJECT_TAGS else etree.QName(el).localname


def _text_of(nodes):
    return "".join(t.text or "" for n in nodes for t in n.iter(W_T, w("delText")))


def _boxes(el):
    """The text boxes in an element: not the second copy that is kept for old
    versions of Word, and not a box inside a box."""
    for box in el.iter(W_TXBX):
        for a in box.iterancestors():
            if a is el:
                yield box
                break
            if a.tag in (FALLBACK, W_TXBX):
                break


def _depth_change(el):
    kinds = [f.get(w("fldCharType")) for f in el.iter(W_FLDCHAR)]
    return kinds.count("begin") - kinds.count("end")


def _plain_piece(el):
    """The text a run child stands for, or None if it is not plain text."""
    if el.tag in (W_T, w("delText")) and not len(el):
        return re.sub(r"[\r\n\f]", " ", el.text or "")
    if el.tag == w("tab") and not el.attrib:
        return "\t"
    if el.tag == w("br"):
        kind = el.get(w("type"))
        if el.get(w("clear")) is None:
            return {None: "\n", "textWrapping": "\n", "page": "\f"}.get(kind)
    if el.tag == w("cr"):
        return "\n"
    return None


def _run_items(run, link):
    rpr = run.find(W_RPR)
    out = []
    if rpr is not None and rpr.find(w("vanish")) is not None and _on(rpr.find(w("vanish"))):
        return [Item("keep", nodes=[run], link=link, label="hidden text")]
    for child in run:
        if child.tag == W_RPR or child.tag in NOISE:
            continue
        piece = _plain_piece(child)
        if piece is not None:
            if out and out[-1].kind == "text":
                out[-1].text += piece
            else:
                out.append(Item("text", piece, rpr, link))
            continue
        if child.tag == KEEP:
            out.append(Item("ref", id=child.get(w("id")), link=link))
            continue
        alone = etree.Element(W_R, nsmap=run.nsmap)
        if rpr is not None:
            alone.append(deepcopy(rpr))
        alone.append(deepcopy(child))
        if child.tag == w("commentReference"):
            out.append(Item("mark", nodes=[alone], end=True))
        else:
            label = "text box" if any(p.get(BOXED) for p in child.iter(W_P)) else _label(child)
            # A shape is often stored twice; the first form is the current one.
            shown = _text_of([child[0] if len(child) else child]) if label == "shape" else ""
            out.append(Item("keep", nodes=[alone], link=link,
                            label=label + (": " + shown if shown else "")))
    return out


def _simple_link(el):
    return (el.get(RID) or el.get(w("anchor"))) and all(
        c.tag in NOISE or (c.tag == W_R and all(
            i.kind == "text" for i in _run_items(c, None))) for c in el)


def read_items(p, changes=False):
    """The content of a paragraph as a list of Item. With changes=True (for new
    paragraphs) tracked changes are opened up instead of being kept things."""
    out, field, depth = [], [], 0
    for el in p:
        if not isinstance(el.tag, str) or el.tag == W_PPR or (el.tag in NOISE and not depth):
            continue
        change = _depth_change(el)
        if depth or change > 0:             # a field runs from its "begin" to its "end"
            field.append(el)
            depth += change
            if depth <= 0:
                out.append(Item("keep", nodes=field, label="field: " + _text_of(field)))
                field, depth = [], 0
        elif el.tag == W_R:
            out += _run_items(el, None)
        elif changes and el.tag in (w("ins"), w("del")):
            for item in [i for run in el.iter(W_R) for i in _run_items(run, None)]:
                item.change = el
                out.append(item)
        elif el.tag in RANGES:
            out.append(Item("mark", nodes=[el], end=RANGES[el.tag][1] == "End"))
        elif el.tag == W_LINK and _simple_link(el):
            for run in el.iter(W_R):
                out += _run_items(run, el)
        else:
            text = _text_of([el])
            out.append(Item("keep", nodes=[el], label=_label(el) + (": " + text if text else "")))
    if field:
        out.append(Item("keep", nodes=field, label="field"))
    return out


def flat(items):
    """Text of the items, one character per kept thing; positions match _split_at."""
    return "".join(i.text if i.kind == "text" else OBJECT_CHAR if i.kind == "keep" else ""
                   for i in items)


INLINE_TAG = re.compile(r"</?(?:a|b|i|u|s|em|strong|sup|sub|span|p)\b[^<>]*>", re.I)


def _phrase(text):
    """The text to find or to put in, without the HTML a model may have copied along."""
    text = re.sub(r"<br\b[^<>]*>", "\n", text, flags=re.I)
    text = unescape(INLINE_TAG.sub("", text)).replace("\r\n", "\n")
    if re.search(r"[\x00-\x08\x0b-\x1f\ufffc\ufffe\uffff\ud800-\udfff]", text):
        raise EditError("the text holds characters a Word file cannot store")
    return text


def _pattern(find, flags=0):
    """Matches the text as whole words and whole numbers; any space matches any
    other, and straight quotes match curly ones."""
    out = []
    for piece in re.findall(r"\s+|['\u2018\u2019]|[\"\u201c\u201d]|.", find):
        out.append(r"\s+" if piece.isspace() and re.search(r"[\t\n]", piece)
                   else r"[ \u00a0]+" if piece.isspace() else "['\u2018\u2019]" if piece in "'\u2018\u2019"
                   else "[\"\u201c\u201d]" if piece in "\"\u201c\u201d" else re.escape(piece))
    before = r"(?<!\w)" if re.match(r"\w", find) else ""
    after = r"(?!\w)" if re.search(r"\w\Z", find) else ""
    if find[0].isdigit():
        before += r"(?<!\d[.,])"
    if find[-1].isdigit():
        after += r"(?![.,]\d)"
    return re.compile(before + "".join(out) + after, flags)


def _alike(text):
    """Text for comparing: no-break spaces and curly quotes count as plain ones."""
    return text.translate({0xa0: " ", 0x2018: "'", 0x2019: "'", 0x201c: '"', 0x201d: '"'})


def _swap(items, spots):
    """Put new texts at places of a paragraph. spots: [(start, end, text)] in the
    order of flat(items). Each part of a new text looks like the part it stands
    for: "th" in a new date is raised if it was raised in the old one."""
    owner = []                              # the item of every position
    for item in items:
        if item.kind != "mark":
            owner += [item] * (len(item.text) if item.kind == "text" else 1)
    text, out, at = flat(items), [], 0

    def add(piece, item):
        if item.kind != "text":
            out.append(item)
        elif piece and out and isinstance(out[-1], tuple) and out[-1][1] is item:
            out[-1] = (out[-1][0] + piece, item)
        elif piece:
            out.append((piece, item))

    def keep(start, end):
        for n in range(start, end):
            add(text[n], owner[n])

    def main(start, end):
        weight = {}
        for item in owner[start:end]:
            weight[id(item)] = weight.get(id(item), 0) + 1
        return max(owner[start:end], key=lambda i: weight[id(i)])

    for start, end, new in spots:
        keep(at, start)
        at = end
        old = [(start + m.start(), start + m.end()) for m in WORDS.finditer(text[start:end])]
        fresh = WORDS.findall(new)
        ops = SequenceMatcher(None, [_alike(text[a:b]) for a, b in old], [_alike(t) for t in fresh],
                              autojunk=False).get_opcodes()
        for op, i1, i2, j1, j2 in ops:
            if op == "equal":
                keep(old[i1][0], old[i2 - 1][1])
            elif op == "replace" and i2 - i1 == j2 - j1:
                for (a, b), piece in zip(old[i1:i2], fresh[j1:j2]):
                    add(piece, main(a, b))
            elif op != "delete":
                a, b = (old[i1][0], old[i2 - 1][1]) if op == "replace" else (start, end)
                add("".join(fresh[j1:j2]), main(a, b))
    keep(at, len(text))
    return [e if isinstance(e, Item) else Item("text", e[0], e[1].rpr, e[1].link) for e in out]


def readable(items):
    out, change = [], None
    for i in items:
        if i.kind == "mark":
            continue
        if i.change is not change:
            out.append(("]" if change is not None else "")
                       + ("[%s: " % LABELS[i.change.tag] if i.change is not None else ""))
            change = i.change
        out.append(i.text if i.kind == "text" else "[%s]" % i.label)
    return ("".join(out) + ("]" if change is not None else "")).replace("\f", "\n")


def write_items(p, items):
    """Replace the content of p (all but its w:pPr) with the items."""
    for child in list(p):
        if child.tag != W_PPR:
            p.remove(child)
    holder, around = p, None                # around: the link or tracked change we are in
    for n, item in enumerate(items):
        here = item.link if item.link is not None else item.change
        if item.kind == "mark":             # inside a link only if the link goes on after it
            after = next((i for i in items[n + 1:] if i.kind != "mark"), None)
            here = around if after is not None and around in (after.link, after.change) else None
        if here is not around:
            around = here
            holder = p
            if around is not None:
                holder = etree.SubElement(p, around.tag)
                holder.attrib.update(around.attrib)
        if item.kind != "text":
            holder.extend(item.nodes)
            continue
        run = etree.SubElement(holder, W_R)
        if item.rpr is not None and len(item.rpr):
            run.append(deepcopy(item.rpr))
        for piece in re.split(r"([\t\n\f])", item.text):
            if piece == "\t":
                etree.SubElement(run, w("tab"))
            elif piece in ("\n", "\f") and piece:
                br = etree.SubElement(run, w("br"))
                if piece == "\f":
                    br.set(w("type"), "page")
            elif piece:
                add_t(run, piece)
                if holder.tag == w("del"):
                    run[-1].tag = w("delText")


def _moved(old, new, places):
    """Where positions in the old text are in the new one. places: [(position, is end)]"""
    ops = SequenceMatcher(None, old, new, autojunk=False).get_opcodes()
    out, last = [], 0
    for at, end in places:
        to = 0 if end else len(new)
        for op, i1, i2, j1, j2 in ops:
            if (i1 < at <= i2) if end else (i1 <= at < i2):
                to = j1 + at - i1 if op == "equal" else (j2 if end else j1)
                break
        last = max(last, to)                # marks never change their order
        out.append(last)
    return out


def _shifted(spots, places):
    """Like _moved, for texts put in at known spots [(start, end, text)]: a mark
    inside such a spot goes to its edge, so that it takes in the whole new text."""
    out, last = [], 0
    for at, end in places:
        to = at
        for a, b, text in spots:
            if at >= b:
                to += len(text) - (b - a)
            elif at > a:
                to += a - at + (len(text) if end else 0)
        last = max(last, to)
        out.append(last)
    return out


def _carry_marks(old, new, spots=None):
    """Put the invisible marks of the old items at the matching place in the new ones."""
    marks, places, at = [], [], 0
    for item in old:
        if item.kind == "mark":
            marks.append(item)
            places.append((at, item.end))
        else:
            at += len(item.text) if item.kind == "text" else 1
    if not marks:
        return new
    waiting = list(zip(_moved(flat(old), flat(new), places) if spots is None
                       else _shifted(spots, places), marks))
    out, at = [], 0
    for item in new:
        size = len(item.text) if item.kind == "text" else 1
        rest, start = item, at
        while waiting and waiting[0][0] < at + size:
            place, mark = waiting.pop(0)
            if place > start:               # only text is longer than one position
                cut = place - start
                out.append(Item("text", rest.text[:cut], rest.rpr, rest.link,
                                change=rest.change))
                rest = Item("text", rest.text[cut:], rest.rpr, rest.link,
                            change=rest.change)
                start = place
            out.append(mark)
        out.append(rest)
        at += size
    return out + [mark for _at, mark in waiting]


# ============================================================ run formatting

def _main_run(items):
    """The run that stands for the paragraph: the font, size and colour most of
    its text has. (A stray full stop without a font must not count.)"""
    weight, longest = {}, {}
    for item in items:
        if item.kind == "text":
            seen = look(item.rpr)
            key = tuple(seen.get(k) for k in SHARED)
            weight[key] = weight.get(key, 0) + len(item.text)
            if key not in longest or len(item.text) > len(longest[key].text):
                longest[key] = item
    return longest[max(weight, key=weight.get)] if weight else None


def _shared(items):
    """Formatting shown once, on the paragraph; runs only say how they differ."""
    main = _main_run(items)
    seen = look(main.rpr) if main else {}
    return {k: seen[k] for k in SHARED if k in seen}


def _base(items, ppr):
    """Formatting for new text in this paragraph: that of most of its text,
    without bold and the like."""
    main = _main_run(items)
    rpr = main.rpr if main else ppr.find(W_RPR) if ppr is not None else None
    base = deepcopy(rpr) if rpr is not None else etree.Element(W_RPR)
    drop = [w(t) for t in MARKUP] + list(TRACKED)
    for child in list(base):
        if child.tag in drop:
            base.remove(child)
    return base


def _overlay(base, new):
    out = deepcopy(base)
    for child in sorted(new if new is not None else (), key=lambda c: c.tag == UNSET):
        if child.tag == UNSET:              # "font-size:inherit": without the paragraph's own
            for key, tag in SHARED.items():
                if child.get(w(key)) is not None:
                    for old in out.findall(w(tag)) + (out.findall(w("szCs")) if key == "sz" else []):
                        out.remove(old)
            continue
        old = out.find(child.tag)
        child = deepcopy(child)
        if old is not None:
            if child.tag == w("rFonts") and old.get(w("eastAsia")):
                child.set(w("eastAsia"), old.get(w("eastAsia")))
            out.remove(old)
        out.append(child)
    _sort(out, RPR_ORDER)
    return out


# A paragraph cannot hold another one: <footnote><p>text</p></footnote> is just its text.
NOTE_P = re.compile(r"(<footnote\b[^>]*>)\s*<p\b[^>]*>((?:(?!</?p\b|</footnote).)*)</p>\s*(</footnote>)", re.S | re.I)
WORDS = re.compile(r"\d+|[^\W\d]+|\s+|.", re.S)


def _owners(old, new):
    """For every position in the new content, the old item its word comes from or
    stands in for."""
    owner = []
    for item in old:
        if item.kind != "mark":
            owner += [item] * (len(item.text) if item.kind == "text" else 1)
    a, b = ([(m.start(), m.end()) for m in WORDS.finditer(flat(items))] for items in (old, new))
    before, after = flat(old), flat(new)
    out = [None] * len(after)
    for op, i1, i2, j1, j2 in SequenceMatcher(None, [before[s:e] for s, e in a], [after[s:e] for s, e in b],
                                              autojunk=False).get_opcodes():
        for n, j in enumerate(range(j1, j2)):
            start, end = b[j]
            if op == "equal":
                out[start:end] = owner[a[i1 + n][0]:a[i1 + n][1]]
            elif owner:                     # word for word, then like the last one before it
                i = min(i1 + n, i2 - 1) if op == "replace" else max(i1 - 1, 0)
                out[start:end] = [owner[a[i][0]]] * (end - start)
    return out


def _format(items, base, known=()):
    """Give new text its full formatting. Text that looks like a run the
    paragraph already had gets exactly that run's properties."""
    originals = {}
    for item in known:
        if item.kind == "text":
            originals.setdefault(tuple(sorted(look(item.rpr).items())), []).append(item)
    exact = {id(i): etree.tostring(i.rpr) if i.rpr is not None and len(i.rpr) else b""
             for group in originals.values() for i in group}
    owners, at, out = None, 0, []
    for item in items:
        start = at
        at += len(item.text) if item.kind == "text" else item.kind != "mark"
        out.append(item)
        if item.kind == "text":
            full = _overlay(base, item.rpr)
            if item.rpr is not None and any(c.tag not in SEEN for c in item.rpr):
                item.rpr = full             # such as shading or small capitals
                continue
            same = originals.get(tuple(sorted(look(full).items())), [])
            own = next((o for o in same if o.text in item.text or item.text in o.text), None)
            item.rpr = own.rpr if own else same[0].rpr if same else full
            if len({exact[id(o)] for o in same}) > 1:
                # Runs that look alike here differ in something the HTML does not
                # show, such as letter spacing: every word keeps its own.
                owners = owners or _owners(known, items)
                alike = {id(o) for o in same}
                pieces = []
                for char, o in zip(item.text, owners[start:at]):
                    rpr = o.rpr if id(o) in alike else pieces[-1][1] if pieces else item.rpr
                    if pieces and pieces[-1][1] is rpr:
                        pieces[-1][0] += char
                    else:
                        pieces.append([char, rpr])
                out[-1:] = [Item("text", text, rpr, item.link, change=item.change) for text, rpr in pieces]
    items[:] = out


def _merge_ppr(p, new):
    """Set the paragraph properties the HTML spelled out; keep all others."""
    if new is None:
        return
    ppr = p.find(W_PPR)
    if ppr is None:
        ppr = etree.Element(W_PPR)
        p.insert(0, ppr)
    for child in new:
        if child.tag in (W_PSTYLE, W_RPR, W_NUMPR):
            continue
        old = ppr.find(child.tag)
        if old is None or len(child):
            if old is not None:
                ppr.remove(old)
            old = deepcopy(child)
            ppr.append(old)
        else:
            for a, b in (("firstLine", "hanging"), ("hanging", "firstLine")):
                if child.get(w(a)) is not None and old.get(w(b)) is not None:
                    del old.attrib[w(b)]
            old.attrib.update(child.attrib)
        if old.tag == w("shd") and old.get(W_VAL) is None:
            old.set(W_VAL, "clear")
    sort_ppr(ppr)


def _set_style(p, style):
    ppr = p.find(W_PPR)
    if ppr is None:
        ppr = etree.Element(W_PPR)
        p.insert(0, ppr)
    ref = ppr.find(W_PSTYLE)
    if ref is None:
        ref = etree.Element(W_PSTYLE)
        ppr.insert(0, ref)
    ref.set(W_VAL, style)


# ============================================================ the editor

class _FragmentBuilder(_Builder):
    """The plain HTML reader, for pieces of HTML that may point at kept things."""

    def __init__(self, parts, doc, scope, warn, keeps, change_id=0):
        super().__init__(parts, doc, scope, warn)
        self.keeps = keeps
        self.changes = max(self.changes, change_id - 9000)      # ids of tracked changes are unique
        self.asked = {}                     # new list -> the start and type the HTML asked for
        self.before = len(self.rels.root)
        for rel in self.rels.root:          # use the links the document already has
            if isinstance(rel.tag, str) and rel.get("TargetMode") == "External":
                kind = rel.get("Type", "").rsplit("/", 1)[-1]
                self.rels.added[(kind, rel.get("Target"), True)] = rel.get("Id")

    def decls(self, style, kind):
        """The usual reading, plus "inherit": without the paragraph's own value."""
        rest, unset = [], []
        for name, value in parse_style(style):
            key = next((k for k, css in CSS_NAME.items() if css == name.lower()), None)
            if key and value.lower() == "inherit":
                unset.append(("--%s-docxUnset-%s" % (self.pw, key), "1"))
            else:
                rest.append("%s:%s" % (name, value))
        own, runs = super().decls(";".join(rest), kind)
        return (own + unset, runs) if kind == "r" else (own, runs)

    def image(self, node, run):
        name = node.get("id")
        if name is None:
            return super().image(node, run)
        if name not in self.keeps:
            raise EditError("<img id=\"%s\"> does not belong to this paragraph" % name)
        etree.SubElement(run, "x-ml").set("data-x", jdump([self.pw + ":docxKeep", {self.pw + ":id": name}]))

    def list(self, node, dst, level, number):
        before = set(self.numbering.ids)
        super().list(node, dst, level, number)
        css = {n.lower(): v.lower() for n, v in parse_style(node.get("style") or "")}
        fmt = OL_TYPES.get(node.get("type") or "") or OL_TYPES.get(css.get("list-style-type", ""))
        for new in self.numbering.ids - before:
            self.asked.setdefault(new, (node.get("start"), fmt))    # an inner list is there first

    def save(self):
        self.numbering.save(posixpath.dirname(self.doc), self.rels, self._override)
        if len(self.rels.root) != self.before:
            self.rels.save(self.parts)


def _not_found(result):
    if result["kept"]:
        return "it only occurs where it cannot be changed: " + ", ".join(result["kept"])
    return ("\"%s\" does not occur in the document as whole words with this upper and lower case"
            % result["before"])


class Editor:
    def __init__(self, parts, part=None, prefix=""):
        """part: a header or footer to edit in place of the body; its ids start with prefix."""
        self.parts = dict(parts)
        self.part, self.prefix = part, prefix
        main = main_part(self.parts)
        self.doc = part or main
        if self.doc not in self.parts:
            raise ValueError("this is not a Word document")
        source = self.parts[self.doc]
        self.version = hashlib.sha256(source).hexdigest()[:8]
        self.root = etree.fromstring(source, parser())
        self.body = self.root if part else self.root.find(w("body"))
        if self.body is None:
            raise ValueError("the document has no body")
        self.changed = False
        name = find_rel(self.parts, main, "/styles")
        found = etree.fromstring(self.parts[name], parser()).iter(w("style")) if name else ()
        self.styles = {s.get(w("styleId")): s for s in found if s.get(w("styleId"))}
        self.numbering = Numbering(self.parts, main, self.styles)
        self.note_names = {}                # {(tag, id) of a note's mark: "footnote 2"}
        self.short = None                   # {css: short class name}, see _short_names
        self.blocks, self.ids, self.locked = {}, {}, {}
        self.next = 1
        for el in self._children(self.body):
            self._add(el, self._name())
        self._lock()

    def _name(self):
        self.next += 1
        return "%sb%d" % (self.prefix, self.next - 1)

    # ---- ids

    def _children(self, holder):
        """Paragraphs and tables of a body or cell, content controls opened up."""
        for el in holder:
            if el.tag in (W_P, W_TBL):
                yield el
            elif el.tag in WRAPPERS or el.tag in NOTES and el.get(w("type")) in (None, "normal"):
                yield from self._children(el)

    def _rows(self, table):
        def look_in(holder, tag):
            for el in holder:
                if el.tag == tag:
                    yield el
                elif el.tag in WRAPPERS:
                    yield from look_in(el, tag)
        for row in look_in(table, W_TR):
            yield row, list(look_in(row, W_TC))

    def _add(self, el, name):
        self.blocks[name] = el
        self.ids[el] = name
        if next(el.iterancestors(W_TXBX), None) is not None:
            el.set(BOXED, name)
        if el.tag == W_P:
            inside = [child for box in _boxes(el) for child in self._children(box)]
            for n, child in enumerate(inside, 1):
                self._add(child, "%s.t%d" % (name, n))
        if el.tag == W_TBL:
            n = 0
            for _row, cells in self._rows(el):
                for cell in cells:
                    for child in self._children(cell):
                        n += 1
                        self._add(child, "%s.%d" % (name, n))

    def _write(self, el, items):
        """write_items puts copies of kept things into the paragraph, so the ids of
        what is inside its text boxes must move to these copies."""
        write_items(el, items)
        for child in el.iter(W_P, W_TBL):
            name = child.get(BOXED)
            if name is not None and child is not el and child is not self.blocks.get(name):
                old = self.blocks.get(name)
                self.ids.pop(old, None)
                if old in self.locked:
                    self.locked[child] = self.locked.pop(old)
                self.blocks[name], self.ids[child] = child, name

    @staticmethod
    def _copies(el):
        """[(text box, its second copy for old versions of Word)] around a block."""
        out = []
        for box in el.iterancestors(W_TXBX):
            choice = next((a for a in box.iterancestors() if a.tag in (CHOICE, FALLBACK)), None)
            if choice is None or choice.tag == FALLBACK:
                continue
            other = choice.getparent().find(FALLBACK)
            mine, theirs = list(_boxes(choice)), list(_boxes(other)) if other is not None else []
            if box in mine and len(mine) == len(theirs):
                out.append((box, theirs[mine.index(box)]))
        return out

    @staticmethod
    def _sync(copies):
        for box, other in copies:
            for child in list(other):
                other.remove(child)
            for child in box:
                other.append(deepcopy(child))
            for child in other.iter(W_P, W_TBL):
                child.attrib.pop(BOXED, None)

    def _lock(self):
        """Paragraphs whose change could damage the document."""
        depth = 0
        for p in self.body.iter(W_P):
            before = depth
            depth += _depth_change(p)
            if p not in self.ids:
                continue
            if before > 0 or depth > 0:
                self.locked[p] = "part of a field, such as a table of contents"
            elif any(el.tag in TRACKED for el in p.iter()):
                self.locked[p] = "has tracked changes"

    def _block(self, name):
        if name not in self.blocks:
            raise EditError("there is no block \"%s\"" % name)
        el = self.blocks[name]
        if el is None:
            raise EditError("block %s was deleted" % name)
        return el

    # ---- reading

    def _style_of(self, p):
        ref = p.find("%s/%s" % (W_PPR, W_PSTYLE))
        return ref.get(W_VAL) if ref is not None else None

    def _style_name(self, style):
        name = self.styles[style].find(w("name")) if style in self.styles else None
        return (name.get(W_VAL) or "").lower() if name is not None else ""

    def _level(self, p):
        """1-9 for a heading, else None."""
        own = p.find("%s/%s" % (W_PPR, w("outlineLvl")))
        style, seen = self._style_of(p), set()
        while own is None and style in self.styles and style not in seen:
            seen.add(style)
            named = re.fullmatch(r"heading ([1-9])", self._style_name(style))
            if named:
                return int(named.group(1))
            own = self.styles[style].find("%s/%s" % (W_PPR, w("outlineLvl")))
            based = self.styles[style].find(w("basedOn"))
            style = based.get(W_VAL) if based is not None else None
        value = own.get(W_VAL) if own is not None else ""
        return int(value) + 1 if (value or "").isdigit() and int(value) < 9 else None

    def _heading_style(self, level):
        return next((i for i in self.styles if self._style_name(i) == "heading %d" % level), None)

    def _tag(self, p):
        level = self._level(p)
        return "h%d" % level if level and level <= 6 else "p"

    def _top(self):
        return [el for el in self._children(self.body)]

    def text(self, name):
        """The readable text of a block; kept things are named in [brackets]."""
        el = self._block(name)
        if el.tag == W_TBL:
            return "\n".join(" | ".join(" ".join(readable(read_items(p)) for p in self._children(c)
                                                 if p.tag == W_P) for c in cells)
                             for _row, cells in self._rows(el))
        return readable(read_items(el))

    def outline(self, step=50):
        """[{id, last, level, num, text}] for every heading. A document without
        headings is cut into pieces of `step` blocks (level None)."""
        top, labels = self._top(), self.numbering.labels(self.body)
        starts = [(n, self._level(el)) for n, el in enumerate(top) if el.tag == W_P
                  and self._level(el) and readable(read_items(el)).strip()]
        if not starts:
            starts = [(n, None) for n in range(0, len(top), step)]
        elif starts[0][0] > 0:
            starts.insert(0, (0, None))     # what comes before the first heading
        out = []
        for k, (n, level) in enumerate(starts):
            end = next((m for m, other in starts[k + 1:]
                        if level is None or other <= level), len(top))
            text = next((t for t in (" ".join(self.text(self.ids[el]).split())
                                     for el in top[n:end]) if t), "")
            out.append({"id": self.ids[top[n]], "last": self.ids[top[end - 1]], "level": level,
                        "num": labels.get(top[n], ""), "text": text[:80]})
        return out

    def find(self, text):
        """[{id, text}] of every paragraph that contains the text (case ignored)."""
        want = " ".join(text.lower().split())
        out = []
        for p in self.body.iter(W_P):
            if want and p in self.ids:
                have = " ".join(readable(read_items(p)).split())
                if want in have.lower():
                    out.append({"id": self.ids[p], "text": have})
        return out

    def _between(self, first, last):
        top = self._top()
        names = [self.ids[el] for el in top]
        for name in (first, last):
            if name is not None and name not in names:
                self._block(name)
                raise EditError("%s is inside a table or text box; name the block around it instead" % name)
        start = names.index(first) if first else 0
        end = names.index(last) if last else len(names) - 1
        return top[start:end + 1]

    def view(self, first=None, last=None, section=None):
        """Compact HTML of the document, of the blocks first..last, or of the
        section that starts with the heading `section`."""
        if section is not None:
            entry = next((e for e in self.outline() if e["id"] == section), None)
            if entry is None:
                self._block(section)
                raise EditError("%s does not start a section; see the outline" % section)
            first, last = entry["id"], entry["last"]
        used = set()
        self._short_names()
        lines = self._lines(first, last, used)
        return "<main data-doc=\"%s\">\n%s%s\n</main>\n" % (
            self.version, self._style_guide(used), "\n".join(lines))

    def _lines(self, first, last, used):
        labels = self.numbering.labels(self.body)
        self._name_notes()
        return [self._block_html(el, labels, used) for el in self._between(first, last)]

    def _block_html(self, el, labels, used):
        name = self.ids[el]
        if el.tag == W_TBL:
            return self._table_html(el, name, labels, used)
        tag, style = self._tag(el), self._style_of(el)
        items, ppr = read_items(el), el.find(W_PPR)
        attrs = [("id", name)]
        used.add(style)
        if style:
            attrs.append(("class", style))
        if el in labels:
            attrs.append(("data-num", labels[el]))
        if el in self.locked:
            attrs.append(("data-locked", self.locked[el]))
        shared = _shared(items)
        css = self._block_css(el, items)
        if css in (self.short or {}):
            used.add(self.short[css])
            if style:
                attrs[1] = ("class", style + " " + self.short[css])
            else:
                attrs.insert(1, ("class", self.short[css]))
        elif css:
            attrs.append(("style", css))
        out = ["<%s%s>%s</%s>" % (tag, "".join(' %s="%s"' % (k, escape(v)) for k, v in attrs),
                                  self._inline_html(name, items, shared, used), tag)]
        for n, item in enumerate((i for i in items if i.kind == "keep"), 1):
            for box in (b for node in item.nodes for b in _boxes(node)):
                inside = [self.blocks.get(c.get(BOXED)) for c in self._children(box)]
                out.append('<div data-box="%s.k%d">\n%s\n</div>' % (name, n, "\n".join(
                    self._block_html(c, labels, used) for c in inside if c is not None)))
        return "\n".join(out)

    def _block_css(self, el, items=None):
        """The formatting a paragraph has on top of its style."""
        ppr, css = el.find(W_PPR), []
        if ppr is not None:
            own = deepcopy(ppr)
            for child in own.findall(W_RPR):
                own.remove(child)
            css = ["%s:%s" % d for d in parse_style(encode_bag(own, "p", Stats()))
                   if not d[0].startswith("--")]
        return ";".join(css + _css(_shared(read_items(el) if items is None else items)))

    def _short_names(self):
        """Formatting that many paragraphs repeat gets a class name (f1, f2 ...), so
        that it is written once. The names depend only on the file, so another
        Editor for the same file knows them too."""
        if self.short is None:
            count = {}
            for el in self.ids:
                css = self._block_css(el) if el.tag == W_P else ""
                if css:
                    count[css] = count.get(css, 0) + 1
            often = [css for css, n in count.items() if n >= 3 and (n - 1) * len(css) > 80]
            prefix = "f"
            while any(re.fullmatch(prefix + r"\d+", s) for s in self.styles):
                prefix += "x"
            self.short = {css: "%s%d" % (prefix, n) for n, css in enumerate(often, 1)}
        return self.short

    def _name_notes(self):
        """Number the footnotes and endnotes in the order their marks stand in the text."""
        self.note_names, count = {}, {}
        for mark in self.body.iter(*NOTES.values()):
            key = (mark.tag, mark.get(w("id")))
            if key not in self.note_names:
                count[mark.tag] = count.get(mark.tag, 0) + 1
                self.note_names[key] = "%s %d" % (LABELS[mark.tag], count[mark.tag])
        return self.note_names

    def _href(self, link):
        if link.get(RID):
            return self.targets().get(link.get(RID), "")
        return "#" + (link.get(w("anchor")) or "")

    def targets(self):
        return _targets(self.parts, self.doc)

    def _inline_html(self, name, items, shared, used):
        out, link, kept, k = [], None, 0, 0
        items = [i for i in items if i.kind != "mark"]
        while k < len(items):
            item = items[k]
            if item.link is not link:
                if link is not None:
                    out.append("</a>")
                link = item.link
                if link is not None:
                    out.append('<a href="%s">' % escape(self._href(link)))
            k += 1
            if item.kind == "keep":
                kept += 1
                label = item.label
                if label in ("footnote", "endnote"):
                    mark = next(m for node in item.nodes for m in node.iter(*NOTES.values()))
                    label = self.note_names.get((mark.tag, mark.get(w("id"))), label)
                out.append('<img id="%s.k%d" alt="%s">' % (name, kept, escape(label)))
                continue
            seen, text = look(item.rpr), item.text
            while (k < len(items) and items[k].kind == "text" and items[k].link is link
                   and look(items[k].rpr) == seen):       # Word splits text into many runs
                text += items[k].text
                k += 1
            unset = ["%s:inherit" % CSS_NAME[a] for a in shared if a not in seen]
            seen = {a: b for a, b in seen.items() if a not in shared or shared[a] != b}
            if link is not None and seen.get("style") == "Hyperlink":
                del seen["style"]
            html = escape(text, quote=False).replace("\n", "<br>").replace(
                "\f", '<br class="page-break">')
            for key, tag in (("strike", "s"), ("u", "u"), ("i", "i"), ("b", "b")):
                if seen.get(key):
                    html = "<%s>%s</%s>" % (tag, html, tag)
            if "vertAlign" in seen:
                tag = seen["vertAlign"][:3]
                html = "<%s>%s</%s>" % (tag, html, tag)
            css = ";".join(_css(seen) + unset)
            if css or "style" in seen:
                used.add(seen.get("style"))
                html = "<span%s%s>%s</span>" % (
                    ' class="%s"' % escape(seen["style"]) if "style" in seen else "",
                    ' style="%s"' % escape(css) if css else "", html)
            out.append(html)
        if link is not None:
            out.append("</a>")
        return "".join(out)

    def _table_html(self, table, name, labels, used):
        style = table.find("%s/%s" % (w("tblPr"), w("tblStyle")))
        style = style.get(W_VAL) if style is not None else None
        used.add(style)
        grid = []                           # rows of (column, width, merge, cell)
        for _row, cells in self._rows(table):
            column, line = 0, []
            before = _row.find("%s/%s" % (w("trPr"), w("gridBefore")))
            if before is not None and (before.get(W_VAL) or "").isdigit():
                column = int(before.get(W_VAL))
            for cell in cells:
                span = cell.find("%s/%s" % (w("tcPr"), w("gridSpan")))
                merge = cell.find("%s/%s" % (w("tcPr"), w("vMerge")))
                wide = int(span.get(W_VAL)) if span is not None and (span.get(W_VAL) or "").isdigit() else 1
                state = None if merge is None else (merge.get(W_VAL) or "continue")
                line.append((column, wide, state, cell))
                column += wide
            grid.append(line)
        out = ['<table id="%s"%s>' % (name, ' class="%s"' % escape(style) if style else "")]
        for r, line in enumerate(grid):
            out.append("<tr>")
            for column, wide, state, cell in line:
                if state == "continue":
                    continue
                tall = 1
                while state == "restart" and r + tall < len(grid) and any(
                        c == column and s == "continue" for c, _w, s, _cell in grid[r + tall]):
                    tall += 1
                out.append("<td%s%s>%s</td>" % (
                    ' colspan="%d"' % wide if wide > 1 else "",
                    ' rowspan="%d"' % tall if tall > 1 else "",
                    "".join(self._block_html(c, labels, used) for c in self._children(cell))))
            out.append("</tr>")
        return "\n".join(out + ["</table>"])

    def _style_guide(self, used):
        """What the styles that occur look like, inherited values included."""
        theme = dict(re.findall(r"(--theme-[\w-]+):([^;}]+)", theme_css(self.parts, self.doc)))
        rules, default = {}, ""
        for line in styles_css(self.parts, self.doc).splitlines():
            m = re.fullmatch(r'(?:\.docx-section )?(p|span|table)(?:\[class~="([^"]+)"\])?\{(.*)\}', line)
            if not m or m.group(3).startswith("counter-increment"):
                continue
            css = re.sub(r"var\((--[\w-]+)\)", lambda v: theme.get(v.group(1), "inherit"), m.group(3))
            if m.group(2) is None:
                default = default or css
            else:
                rules.setdefault(m.group(2), css)
        rules.update({name: css for css, name in (self.short or {}).items()})
        out = ["p{%s}" % default] if default else []
        out += [".%s{%s}" % (i, rules[i]) for i in sorted(s for s in used if s) if i in rules]
        return "<style>\n%s\n</style>\n" % "\n".join(out) if out else ""

    # ---- editing

    def apply(self, edits):
        """Apply edits in order. edits: a list, {"doc": ..., "edits": [...]}, or
        either as JSON text. Returns one dict per edit: index, action, id, ok, and
        before / after / new_ids / warnings, or error. A rejected edit changes nothing."""
        edits, version = _read_edits(edits)
        if version is not None and version != self.version:
            raise EditError("these edits were made for another version of the document "
                            "(%s, this one is %s)" % (version, self.version))
        if "class=" in json.dumps(edits, default=str):
            self._short_names()             # before anything changes
        everywhere = [(n, e) for n, e in enumerate(edits)
                      if isinstance(e, dict) and e.get("action") == REPLACE_ALL]
        done = self._replace_all(everywhere)
        results, tails = [], {}
        for n, edit in enumerate(edits):
            result = {"index": n, "action": None, "id": None, "ok": False}
            parts = self.parts
            results.append(done.get(n, result))
            if n in done:
                continue
            try:
                if not isinstance(edit, dict):
                    raise EditError("an edit must be an object")
                action, name, html = edit.get("action"), edit.get("id"), edit.get("html")
                result.update(action=action, id=name)
                if action not in ACTIONS + ROW_ACTIONS:
                    raise EditError("unknown action \"%s\"; use %s"
                                    % (action, ", ".join(ACTIONS + ROW_ACTIONS + (REPLACE_ALL,))))
                if action in ACTIONS and action != "delete" and not isinstance(html, str):
                    raise EditError("\"%s\" needs html" % action)
                el = self._block(name)
                copies = self._copies(el)
                if (self.part or next(el.iterancestors(W_TXBX), None) is not None) \
                        and "<footnote" in json.dumps([html, edit.get("cells")]).lower():
                    raise EditError("a footnote can only be added in the body of the document, not in "
                                    "a header, footer, note or text box")
                if action == "replace":
                    result.update(self._replace(name, el, html))
                elif action == "delete":
                    result.update(self._delete(name, el))
                elif action == "delete_row":
                    result.update(self._delete_row(name, el))
                elif action in ROW_ACTIONS:
                    result.update(self._insert_row(name, el, edit.get("cells"),
                                                   action == "insert_row_after", tails))
                else:
                    result.update(self._insert(name, el, html, action == "insert_after",
                                               edit.get("like"), tails))
                self._sync(copies)
                result["ok"] = True
                self.changed = True
            except (EditError, ValueError, etree.LxmlError) as error:
                result["error"] = str(error)
                self.parts = parts          # without a footnote the edit has made
        self._other_spellings(everywhere, done)
        return results

    def _replace_all(self, edits):
        """Replace texts wherever they occur, all at once, so that one edit never
        finds what another has put in. Where two overlap the longer one wins."""
        results, wanted = {}, []
        for n, edit in edits:
            find, new = edit.get("find"), edit.get("with")
            result = results[n] = {"index": n, "action": REPLACE_ALL, "id": None, "ok": False,
                                   "places": 0, "blocks": [], "kept": [], "warnings": []}
            try:
                if not isinstance(find, str) or not isinstance(new, str):
                    raise EditError("\"replace_all\" needs \"find\" and \"with\"")
                find, new = _phrase(find).strip(), _phrase(new).strip()
                if not re.search(r"\w", find):
                    raise EditError("\"find\" holds no text to look for")
                if find == new:
                    raise EditError("\"find\" and \"with\" are the same")
                wanted.append((n, _pattern(find), new))
                result.update(before=find, after=new)
            except EditError as error:
                result["error"] = str(error)
        covered = set()
        for name in list(self.ids.values()) if wanted else ():
            el = self.blocks[name]          # the paragraph before may have moved it
            if el.tag != W_P:
                continue
            items = read_items(el)
            text = flat(items)
            hits = [(m.start(), m.end(), n, new) for n, pattern, new in wanted for m in pattern.finditer(text)]
            for n, pattern, _new in wanted:
                results[n]["kept"] += ["%s (%s)" % (name, i.label.split(":")[0]) for i in items
                                       if i.kind == "keep" and i.label != "text box" and pattern.search(i.label)]
            spots = []
            for hit in sorted(hits, key=lambda h: (h[0] - h[1], h[2])):
                if any(hit[0] < s[1] and s[0] < hit[1] for s in spots):
                    covered.add(hit[2])
                elif el in self.locked:
                    results[hit[2]]["kept"].append("%s (%s)" % (name, self.locked[el]))
                else:
                    spots.append(hit)
            if not spots:
                continue
            spots.sort()
            links = {id(i.link): i.link for i in items if i.link is not None}
            texts = [(a, b, new) for a, b, _n, new in spots]
            content = _swap(items, texts)
            self._write(el, _carry_marks(items, content, texts))
            self._sync(self._copies(el))
            self.changed = True
            for a, b, n, _new in spots:
                results[n]["places"] += 1
                if name not in results[n]["blocks"]:
                    results[n]["blocks"].append(name)
                for link in links.values():
                    target, shown = self._href(link), "".join(i.text for i in items if i.link is link)
                    if text[a:b] in shown and text[a:b] in target:
                        results[n]["warnings"].append("the link in %s still leads to %s" % (name, target))
        for n, _pattern_, _new in wanted:
            result = results[n]
            result["ok"] = bool(result["places"]) or n in covered
            if n in covered and not result["places"]:
                result["warnings"].append("every place was already changed by a longer text")
            if not result["ok"]:
                result["error"] = _not_found(result)
            elif result["kept"]:
                result["warnings"].append("not changed in " + ", ".join(result["kept"]))
        return results

    def _other_spellings(self, edits, results):
        """Warn where a replaced text is left with other upper and lower case."""
        for n, _edit in edits:
            result = results[n]
            if not result["ok"] or result["before"].lower() in result["after"].lower():
                continue
            pattern, left = _pattern(result["before"], re.I), {}
            for el, name in self.ids.items():
                if el.tag == W_P and self.blocks.get(name) is not None:
                    for m in pattern.finditer(flat(read_items(el))):
                        if _alike(m.group(0)) != _alike(result["before"]):
                            left.setdefault(m.group(0), []).append(name)
            for text, names in left.items():
                result["warnings"].append("\"%s\" is still in %s" % (text, ", ".join(dict.fromkeys(names))))

    def save(self):
        """{part name: bytes} of the document with the edits made so far."""
        parts = dict(self.parts)
        if self.changed:
            boxed = [(el, el.attrib.pop(BOXED)) for el in self.root.iter(W_P, W_TBL) if el.get(BOXED)]
            parts[self.doc] = _serialize(self.root)
            for el, name in boxed:
                el.set(BOXED, name)
        return parts

    def _fragment(self, html, own=None):
        """The HTML of an edit as an element holding its nodes, classes checked.
        own: the paragraph it is for, whose formatting need not be written again."""
        html = NOTE_P.sub(r"\1\2\3", html)
        if html.strip():
            holder = lxml.html.fragment_fromstring(html, create_parent="div")
        else:
            holder = etree.Element("div")
        self.notes = []
        short = {name: css for css, name in (self.short or {}).items()}
        mine = short and own is not None and self._block_css(own)
        for el in holder.iter() if short else ():
            names = (el.get("class") or "").split() if isinstance(el.tag, str) else []
            css = [short[name] for name in names if name in short]
            if css:
                rest = " ".join(name for name in names if name not in short)
                el.attrib.pop("class") if not rest else el.set("class", rest)
                css = [c for c in css if c != mine]
                if css:
                    el.set("style", ";".join(css + [el.get("style") or ""]).rstrip(";"))
        for el in holder.iter():
            if el.tag == "table" and el.get("class") and not set(el.get("class").split()) & set(self.styles):
                self.notes.append("the document has no table style \"%s\"; used the look of its other "
                                  "tables or thin lines" % el.attrib.pop("class"))
            for name in (el.get("class") or "").split() if isinstance(el.tag, str) else ():
                if name not in self.styles and name not in OUR_CLASSES:
                    raise EditError("the document has no style \"%s\"" % name)
        if self.part and next(holder.iter("ul", "ol"), None) is not None:
            raise EditError("a header, footer or note cannot hold a list")
        for el in holder.iter(*HEADINGS):
            if not el.get("class"):
                style = self._heading_style(int(el.tag[1]))
                if style:
                    el.set("class", style)
        return holder

    def _read(self, holder, keeps, single=False):
        """HTML -> (new w:p / w:tbl elements, the builder, warnings)."""
        warn, scope = [], scope_of(self.root)
        for el in holder.iter("del", "ins"):
            if any(local(a) in ("a", "del", "ins") for a in el.iterancestors()) \
                    or next(el.iter("a"), None) is not None:
                raise EditError("a tracked change (<del>, <ins>) cannot be combined with a link "
                                "or another tracked change")
        used = [int(c.get(w("id"))) for c in self.root.iter(*TRACKED)
                if (c.get(w("id")) or "").isdigit()]
        fresh = self._new_notes(holder)
        builder = _FragmentBuilder(dict(self.parts), self.doc, scope, warn, {**keeps, **fresh},
                                   max(used, default=0))
        shaped = etree.Element("div")
        if single:
            builder.paragraph(holder, shaped)
        else:
            builder.blocks(holder, shaped)
        made = etree.Element(w("body"), nsmap=self.root.nsmap)
        dec_blocks(shaped, made, Ctx(scope, warn))
        _finish(made)
        for keep in list(made.iter(KEEP)):
            if keep.get(w("id")) in fresh:
                self._place_mark(keep, fresh[keep.get(w("id"))])
        return list(made), builder, warn

    def _new_notes(self, holder):
        """Write every <footnote> of the HTML into the notes of the document and put
        a pointer in its place. Returns {id of the pointer: number of the note}."""
        if next(holder.iter("endnote"), None) is not None:
            raise EditError("endnotes cannot be added, only footnotes")
        out = {}
        for el in list(holder.iter("footnote")):
            if any(local(a) in ("a", "del", "footnote") for a in el.iterancestors()):
                raise EditError("a footnote cannot stand inside a link, a deletion or another footnote")
            if any(local(c) in BLOCK or local(c) in ("img", "footnote") for c in el.iterdescendants()):
                raise EditError("a footnote holds one paragraph of text, without pictures")
            if not "".join(el.itertext()).strip():
                raise EditError("a footnote needs a text")
            html = escape(el.text or "", quote=False) + "".join(
                etree.tostring(c, method="html", encoding="unicode") for c in el)
            name = "%s%d" % (NEW_NOTE, len(out) + 1)
            out[name] = self._add_note(html.strip())
            pointer = etree.Element("img", id=name)
            pointer.tail = el.tail
            el.getparent().replace(el, pointer)
        return out

    def _notes_part(self):
        """The part with the footnotes; made if the document has none yet."""
        name = find_rel(self.parts, self.doc, "/footnotes")
        if name:
            return name
        folder, n = posixpath.dirname(self.doc), ""
        while posixpath.join(folder, "footnotes%s.xml" % n) in self.parts:
            n = (n or 1) + 1
        name = posixpath.join(folder, "footnotes%s.xml" % n)
        parts = dict(self.parts)
        parts[name] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="%s" xmlns:r="%s">'
                       '%s</w:footnotes>' % (W, R, SEPARATORS)).encode()
        rels = _Rels(parts, self.doc)
        rels.add("footnotes", posixpath.basename(name))
        rels.save(parts)
        types = etree.fromstring(parts["[Content_Types].xml"], parser())
        kind = etree.SubElement(types, "{%s}Override" % etree.QName(types).namespace)
        kind.set("PartName", "/" + name)
        kind.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml")
        parts["[Content_Types].xml"] = _serialize(types)
        self.parts = parts
        return name

    def _style_called(self, name):
        return next((i for i in self.styles if self._style_name(i) == name), None)

    def _add_note(self, html):
        """A new footnote that looks like the ones the document has. Returns its number."""
        part = self._notes_part()           # may add the part to self.parts
        notes = Editor(self.parts, part, "f-")
        used = [int(n.get(w("id"))) for n in notes.root.iter(W_NOTE) if re.fullmatch(r"-?\d+", n.get(w("id")) or "")]
        number = str(max(used + [0]) + 1)
        p, lead, gap, rpr = None, None, " ", None
        for name, old in notes.blocks.items():
            if old.tag != W_P or old in notes.locked or not old.getparent().tag == W_NOTE:
                continue
            items = [i for i in read_items(old) if i.kind != "mark"]
            at = next((n for n, i in enumerate(items) if i.kind == "keep" and i.label == "note number"), None)
            if at is None or any(i.kind == "keep" for i in items[:at]):
                continue
            lead, rest = items[:at + 1], items[at + 1:]
            main = _main_run(rest)
            gap = re.match(r"\s*", flat(rest)).group(0)
            rpr = _base(rest, old.find(W_PPR)) if main else None
            p = etree.Element(W_P, nsmap=notes.root.nsmap)
            if old.find(W_PPR) is not None:
                p.append(deepcopy(old.find(W_PPR)))
            break
        if p is None:
            p = etree.Element(W_P, nsmap=notes.root.nsmap)
            style = self._style_called("footnote text")
            if style:
                _set_style(p, style)
            else:
                gaps = etree.SubElement(etree.SubElement(p, W_PPR), w("spacing"))
                for key, value in (("after", "0"), ("line", "240"), ("lineRule", "auto")):
                    gaps.set(w(key), value)
                rpr = etree.Element(W_RPR)
                for tag in ("sz", "szCs"):
                    etree.SubElement(rpr, w(tag)).set(W_VAL, "20")
            run = etree.Element(W_R, nsmap=notes.root.nsmap)
            run.append(self._mark_look())
            etree.SubElement(run, w("footnoteRef"))
            lead = [Item("keep", nodes=[run], label="note number")]
        note = etree.SubElement(notes.root, W_NOTE)
        note.set(w("id"), number)
        note.append(p)
        write_items(p, lead + [Item("text", gap + "x", rpr)])
        name = notes._name()
        notes._add(p, name)
        before = "".join(escape(i.text) if i.kind == "text" else '<img id="%s.k1">' % name for i in lead)
        notes._replace(name, p, "<p>%s%s%s</p>" % (before, gap, html))
        notes.changed = True
        self.parts = notes.save()
        return number

    def _mark_look(self):
        """The formatting of a footnote's number: that of the first one, else raised."""
        for mark in self.body.iter(W_MARK):
            rpr = mark.getparent().find(W_RPR)
            if rpr is not None and (rpr.find(w("rStyle")) is not None or rpr.find(w("vertAlign")) is not None):
                rpr = deepcopy(rpr)
                for child in list(rpr):
                    if child.tag not in (w("rStyle"), w("vertAlign")):
                        rpr.remove(child)
                return rpr
        rpr, style = etree.Element(W_RPR), self._style_called("footnote reference")
        if style:
            etree.SubElement(rpr, w("rStyle")).set(W_VAL, style)
        else:
            etree.SubElement(rpr, w("vertAlign")).set(W_VAL, "superscript")
        return rpr

    def _place_mark(self, keep, number):
        """Put the number of a new footnote where the HTML had it, in a run of its own."""
        run = keep.getparent()
        rest = [c for c in run if c is not keep and c.tag != W_RPR]
        after = [c for c in keep.itersiblings()]
        mark = etree.Element(W_R, nsmap=run.nsmap)
        mark.append(self._mark_look())
        etree.SubElement(mark, W_MARK).set(w("id"), number)
        run.addnext(mark)
        run.remove(keep)
        if after:
            tail = etree.Element(W_R, nsmap=run.nsmap)
            if run.find(W_RPR) is not None:
                tail.append(deepcopy(run.find(W_RPR)))
            tail.extend(after)
            mark.addnext(tail)
        if len(after) == len(rest):
            run.getparent().remove(run)

    def _commit(self, builder):
        builder.save()
        self.parts = builder.parts
        if builder.numbering.changed:
            self.numbering = Numbering(self.parts, main_part(self.parts), self.styles)

    def _lock_changes(self, el):
        """New tracked changes are for a person to accept or reject."""
        for p in el.iter(W_P):
            if any(c.tag in TRACKED for c in p.iter()):
                self.locked[p] = "has tracked changes"

    def _replace(self, name, el, html):
        if el.tag == W_TBL:
            raise EditError("%s is a table; replace the paragraphs inside its cells instead" % name)
        if el in self.locked:
            raise EditError("%s cannot be changed: %s" % (name, self.locked[el]))
        holder = self._fragment(html, el)
        inside = [c for c in holder if local(c) in BLOCK]
        loose = (holder.text or "").strip() or any((c.tail or "").strip() for c in inside)
        if inside:
            if len(inside) > 1 or len(holder) > 1 or loose:
                raise EditError("a replacement must be exactly one paragraph; "
                                "use insert_after for more")
            holder = inside[0]
            holder.tail = None
        tag = local(holder)
        if tag not in HEADINGS | {"p", "li", "div"} or any(local(c) in BLOCK for c in holder.iterdescendants()):
            raise EditError("%s is a paragraph and can only be replaced with one paragraph" % name)
        style = next(iter((holder.get("class") or "").split()), None)
        if (tag in HEADINGS and self._tag(el) == tag
                and style == self._heading_style(int(tag[1]))):
            style = None                    # still the same kind of heading: keep its own style
        holder.tag = "p"
        for attr in ("class", "data-list"):
            holder.attrib.pop(attr, None)

        old = read_items(el)
        keeps = {"%s.k%d" % (name, n): i for n, i in enumerate((i for i in old if i.kind == "keep"), 1)}
        made, builder, warn = self._read(holder, keeps, single=True)
        new = read_items(made[0], changes=True)
        placed = [i.id for i in new if i.kind == "ref"]
        lost = [k for k in keeps if k not in placed]
        if lost:
            raise EditError("the replacement must keep %s" % ", ".join(
                "<img id=\"%s\"> (%s)" % (k, keeps[k].label) for k in lost))
        if len(placed) != len(set(placed)):
            raise EditError("an <img id=...> was used more than once")
        before = readable(old)

        links = {}
        for item in old:
            if item.link is not None:
                links.setdefault(self._href(item.link), item.link)
        new_targets = {rel.get("Id"): rel.get("Target") for rel in builder.rels.root}
        plain_links = {id(link) for link in links.values()
                       if not any("style" in look(i.rpr) for i in old if i.link is link)}
        content = []
        for item in new:
            if item.link is not None:
                href = new_targets.get(item.link.get(RID)) or "#" + (item.link.get(w("anchor")) or "")
                item.link = links.get(href, item.link)
                if id(item.link) in plain_links and item.rpr is not None:
                    auto = item.rpr.find(w("rStyle"))   # the reader's default, not asked for
                    if auto is not None and auto.get(W_VAL) == "Hyperlink":
                        item.rpr.remove(auto)
            if item.kind == "ref":
                kept = keeps[item.id]
                if item.change is not None and (kept.link is not None or any(
                        n.tag != W_R or next(n.iter(W_FLDCHAR), None) is not None
                        for n in kept.nodes)):
                    raise EditError("<img id=\"%s\"> (%s) cannot be part of a tracked change"
                                    % (item.id, kept.label))
                item = Item("keep", nodes=kept.nodes, link=kept.link, label=kept.label,
                            change=item.change)
            content.append(item)
        _format(content, _base(old, el.find(W_PPR)), old)
        content = _carry_marks(old, content)
        self._commit(builder)
        self._write(el, content)
        _merge_ppr(el, made[0].find(W_PPR))
        if style is not None and style != self._style_of(el):
            _set_style(el, style)
        self._lock_changes(el)
        return {"before": before, "after": readable(content), "warnings": warn}

    def _donor(self, el):
        """The paragraph a new <p> next to el should look like."""
        if el.tag == W_P and self._level(el) is None:
            return el
        siblings = [c for c in el.getparent() if c.tag == W_P]
        after = [c for c in el.itersiblings() if c.tag == W_P]
        before = [c for c in siblings if c not in after and c is not el]
        for p in after + before[::-1]:
            if self._level(p) is None and readable(read_items(p)).strip():
                return p
        return None

    def _insert(self, name, el, html, after, like, tails):
        holder = self._fragment(html)
        if el in self.locked and "field" in self.locked[el]:
            raise EditError("nothing can be inserted next to %s: %s" % (name, self.locked[el]))
        donor = self._donor(el)
        if like is not None:
            donor = self._block(like)
            if donor.tag != W_P:
                raise EditError("\"like\" must name a paragraph")
        made, builder, warn = self._read(holder, {})
        if not made:
            raise EditError("the html holds nothing to insert")
        joins = self._joins(made[0 if after else -1], donor, like is not None, builder)
        warn += self.notes
        near = self._tables_near(el)
        for p in made:
            if p.tag == W_P:
                self._dress(p, donor, like is not None, joins)
            for table in p.iter(W_TBL):
                dress_table(table, near, self.styles)

        where = el
        if after:
            tail = tails.get(name)          # several inserts after one block keep their order
            if tail is not None and tail.getparent() is el.getparent():
                where = tail
        parent = el.getparent()
        at = parent.index(where) + (1 if after else 0)
        # Word joins tables that touch, and a cell must end with a paragraph.
        prev = parent[at - 1] if at else None
        follow = parent[at] if at < len(parent) else None
        if made[0].tag == W_TBL and prev is not None and prev.tag == W_TBL:
            made.insert(0, etree.Element(W_P, nsmap=self.root.nsmap))
        if made[-1].tag == W_TBL and (follow.tag == W_TBL if follow is not None else parent.tag == W_TC):
            made.append(etree.Element(W_P, nsmap=self.root.nsmap))
        lists = {n.get(W_VAL) for child in made for n in child.iter(w("numId"))}
        if not lists & set(builder.asked):
            builder.numbering.changed = False       # every item joined a list that exists
        self._commit(builder)
        for n, child in enumerate(made):
            parent.insert(at + n, child)
        if after:
            tails[name] = made[-1]
        new_ids = []
        for child in made:
            new_ids.append(self._name())
            self._add(child, new_ids[-1])
            self._lock_changes(child)
        return {"new_ids": new_ids, "after": "\n".join(self.text(i) for i in new_ids),
                "warnings": warn}

    def _tables_near(self, el):
        """The tables of the document: from el back to the start, then the ones after it."""
        before, after, passed = [], [], False
        for child in self.body.iter(el.tag, W_TBL):
            if child.tag == W_TBL:
                (after if passed else before).append(child)
            passed = passed or child is el
        return before[::-1] + after

    def _joins(self, p, donor, forced, builder):
        """The new list that simply goes on with the list of the donor, or None.
        It does if it touches that list, is of the same kind, and does not ask
        for another start or type."""
        ref = self.numbering.ref(donor) if donor is not None else None
        number = _val(p.find("%s/%s" % (W_PPR, W_NUMPR)), "numId") if p.tag == W_P else None
        if ref is None or number is None:
            return None
        fmt = _val(self.numbering.nums[ref[0]][1][ref[1]], "numFmt", "decimal")
        start, asked = builder.asked.get(number, (None, None))
        if (number in builder.asked) != (fmt != "bullet"):
            return None
        if asked is not None and asked != fmt:
            return None
        if start is not None and not forced:
            at = re.search(r"(\d+)\D*$", self.numbering.labels(self.body).get(donor, ""))
            if at is None or start != str(int(at.group(1)) + 1):
                return None
        return number

    def _dress(self, p, donor, forced, joins):
        """Give a new paragraph the formatting of its donor, where that fits.
        joins: the new list whose items become items of the donor's list."""
        ppr = p.find(W_PPR)
        style = self._style_of(p)
        num = ppr.find(W_NUMPR) if ppr is not None else None
        ref = self.numbering.ref(donor) if donor is not None else None
        same = donor is not None and (forced or style is None or style == self._style_of(donor))
        if num is not None:
            same = joins is not None and _val(num, "numId") == joins
        if not same:
            return
        level = num.find(w("ilvl")) if num is not None else None
        deeper = int(level.get(W_VAL)) if level is not None else 0
        items = read_items(p, changes=True)
        source = donor.find(W_PPR)
        copy = deepcopy(source) if source is not None else etree.Element(W_PPR)
        for child in list(copy):
            if child.tag in TRACKED or child.tag in (W_SECTPR, w("pageBreakBefore")):
                copy.remove(child)
        for mark in copy.findall(W_RPR):
            for child in list(mark):
                if child.tag in TRACKED:
                    mark.remove(child)
        if ppr is not None:
            p.remove(ppr)
        p.insert(0, copy)
        _merge_ppr(p, ppr)
        if style is not None and num is None:
            _set_style(p, style)
        if deeper and ref is not None:
            number, base = ref
            level = min(base + deeper, max(self.numbering.nums[number][1]))
            old = copy.find(W_NUMPR)
            if old is not None:
                copy.remove(old)
            new = etree.SubElement(copy, W_NUMPR)
            etree.SubElement(new, w("ilvl")).set(W_VAL, str(level))
            etree.SubElement(new, w("numId")).set(W_VAL, number)
            sort_ppr(copy)
        _format(items, _base(read_items(donor), source))
        write_items(p, items)

    def _delete(self, name, el):
        inside = [p for p in el.iter(W_P) if p in self.locked]
        if inside:
            raise EditError("%s cannot be deleted: %s" % (name, self.locked[inside[0]]))
        if next(el.iter(W_SECTPR), None) is not None:
            raise EditError("%s cannot be deleted: it ends a section and holds its page setup" % name)
        parent = el.getparent()
        others = [c for c in parent if c is not el and (c.tag in (W_P, W_TBL) or c.tag in WRAPPERS)]
        if next(el.iter(w("footnoteRef"), w("endnoteRef")), None) is not None:
            raise EditError("%s cannot be deleted: it holds the number of a note" % name)
        if self.part and parent is self.body and not others:
            raise EditError("%s cannot be deleted: a header or footer needs a paragraph; "
                            "replace it with an empty <p></p> instead" % name)
        if parent is not self.body:
            if not others or (parent.tag == W_TC and others[-1].tag != W_P):
                raise EditError("%s cannot be deleted: its cell, text box or content control "
                                "needs a paragraph; replace it with an empty <p></p> instead" % name)
        k = others and [c for c in parent if c in others or c is el].index(el)
        if el.tag == W_P and 0 < k < len(others) and others[k - 1].tag == W_TBL == others[k].tag:
            raise EditError("%s cannot be deleted: it separates two tables" % name)
        before, warn = self.text(name), []
        marks = {}
        for mark in el.iter(*RANGES):
            marks.setdefault((RANGES[mark.tag][0], mark.get(w("id"))), []).append(mark)
        names = {m.get(w("name")) for m in el.iter(w("bookmarkStart"))} - {None, "_GoBack"}
        for group in marks.values():
            if len(group) == 1:             # its other half is elsewhere: keep this one
                group[0].tail = None
                el.addprevious(group[0])
        parent.remove(el)
        used = " ".join([i.text or "" for i in self.body.iter(w("instrText"))]
                        + [f.get(w("instr")) or "" for f in self.body.iter(w("fldSimple"))]
                        + [h.get(w("anchor")) or "" for h in self.body.iter(W_LINK)]).split()
        if names & set(used):
            warn.append("a cross-reference or link elsewhere points at the deleted text")
        for child in [el] + [d for d in el.iter(W_P, W_TBL) if d is not el]:
            if child in self.ids:
                self.blocks[self.ids.pop(child)] = None
        return {"before": before, "warnings": warn}


    # ---- table rows

    def _row(self, name, el):
        row = next(el.iterancestors(W_TR, W_TXBX), None) if el.tag == W_P else None
        if row is None or row.tag != W_TR:
            raise EditError("%s is not inside a table; name a paragraph of the row" % name)
        for p in row.iter(W_P):
            if p in self.locked:
                raise EditError("the row of %s cannot be used: %s" % (name, self.locked[p]))
        if next(row.iter(w("vMerge")), None) is not None:
            raise EditError("the row of %s has cells merged with other rows; "
                            "replace the whole table instead" % name)
        table = next(a for a in row.iterancestors() if a.tag == W_TBL)
        return table, row, next(cells for r, cells in self._rows(table) if r is row)

    def _forget(self, root):
        for child in root.iter(W_P, W_TBL):
            if child in self.ids:
                self.blocks[self.ids.pop(child)] = None

    def _insert_row(self, name, el, htmls, after, tails):
        table, row, cells = self._row(name, el)
        if not isinstance(htmls, list) or not all(isinstance(h, str) for h in htmls):
            raise EditError("\"cells\" must be a list with the html of every cell")
        if len(htmls) != len(cells):
            raise EditError("the row of %s has %d cells, but %d were given"
                            % (name, len(cells), len(htmls)))
        new = deepcopy(row)
        new.tail = None
        for key in list(new.attrib):
            if split(key)[1] in ("paraId", "textId"):
                del new.attrib[key]
        for mark in list(new.iter(w("tblHeader"))):     # a copy of a heading row is a normal row
            mark.getparent().remove(mark)
        where = tails.get(("row", row), row) if after else row
        if where.getparent() is None:
            where = row
        (where.addnext if after else where.addprevious)(new)
        new_ids, warn, made = [], [], []
        try:
            for cell, html in zip(next(c for r, c in self._rows(table) if r is new), htmls):
                p = next(iter(cell.iter(W_P)), None)
                kept = [c for c in cell if c.tag == w("tcPr")]
                for child in list(cell):
                    if child not in kept:
                        cell.remove(child)
                if p is None:
                    p = etree.Element(W_P)
                p.tail = None
                for key in list(p.attrib):
                    if split(key)[1] in ("paraId", "textId"):
                        del p.attrib[key]
                cell.append(p)
                write_items(p, [i for i in read_items(p) if i.kind == "text"])
                new_ids.append(self._name())
                self._add(p, new_ids[-1])
                result = self._replace(new_ids[-1], p, html)
                made.append(result["after"])
                warn += result["warnings"]
        except (EditError, ValueError, etree.LxmlError):
            self._forget(new)
            new.getparent().remove(new)
            raise
        if after:
            tails[("row", row)] = new
        return {"new_ids": new_ids, "after": " | ".join(made), "warnings": warn}

    def _delete_row(self, name, el):
        table, row, cells = self._row(name, el)
        if sum(1 for _ in self._rows(table)) == 1:
            raise EditError("%s is in the only row; delete the table instead" % name)
        before = " | ".join(" ".join(readable(read_items(p)) for p in c.iter(W_P)) for c in cells)
        for mark in list(row.iter(*RANGES)):
            other = [m for m in self.body.iter(*RANGES) if m is not mark
                     and RANGES[m.tag][0] == RANGES[mark.tag][0] and m.get(w("id")) == mark.get(w("id"))
                     and row not in m.iterancestors()]
            if other:
                raise EditError("the row of %s cannot be deleted: a bookmark or comment "
                                "reaches beyond it" % name)
        self._forget(row)
        row.getparent().remove(row)
        return {"before": before, "warnings": []}


class WholeDocument:
    """The body together with the headers, footers and notes, edited as one."""

    def __init__(self, parts):
        self.body = Editor(parts)
        self.version = self.body.version
        self.parts = dict(parts)
        self.frames = self._find_frames()   # (kind, part name, id prefix)

    def _find_frames(self):
        out, seen, count = [], set(), 0
        for _id, kind, name in rels_for(self.parts, self.body.doc):
            kind = kind.rsplit("/", 1)[-1]
            if name not in self.parts or name in seen:
                continue
            if kind in ("header", "footer"):
                count += 1
                out.append((kind, name, "h%d-" % count))
            elif kind in ("footnotes", "endnotes"):
                out.append((kind, name, "f-" if kind == "footnotes" else "e-"))
            else:
                continue
            seen.add(name)
        return out

    def view(self):
        out, names = [], self.body._name_notes()
        for kind, name, prefix in self.frames:
            frame = Editor(self.parts, name, prefix)
            if kind in ("footnotes", "endnotes"):
                notes = {(NOTES[n.tag], n.get(w("id"))): n for n in frame.root if n.tag in NOTES}
                out += ['<div data-note="%s">\n%s\n</div>' % (label, "\n".join(
                    frame._block_html(p, {}, set()) for p in frame._children(notes[key])))
                    for key, label in names.items() if key in notes]
            elif any(readable(read_items(p)).strip() for p in frame.body.iter(W_P)):
                out.append("<%s>\n%s\n</%s>" % (kind, "\n".join(frame._lines(None, None, set())), kind))
        text = self.body.view()
        return text.replace("</main>", "\n".join(out) + "\n</main>") if out else text

    def apply(self, edits):
        edits, version = _read_edits(edits)
        if version is not None and version != self.version:
            raise EditError("these edits were made for another version of the document "
                            "(%s, this one is %s)" % (version, self.version))
        def frame_of(edit):
            name = str(edit.get("id")) if isinstance(edit, dict) else ""
            return next((p for _k, _n, p in self.frames if name.startswith(p)), "")

        def everywhere(edit):
            return isinstance(edit, dict) and edit.get("action") == REPLACE_ALL
        results = [None] * len(edits)
        # Notes come before the body, so that a text to replace everywhere is not
        # looked for in the footnotes that the same answer adds.
        order = sorted([p for _k, _n, p in self.frames] + [""], key=lambda p: (p not in ("f-", "e-"), p))
        for prefix in order:
            mine = [n for n, edit in enumerate(edits) if frame_of(edit) == prefix or everywhere(edit)]
            if not mine:
                continue
            part = next((n for _k, n, p in self.frames if p == prefix), None)
            editor = Editor(self.parts, part, prefix) if part else self.body
            if not part:                    # what was changed outside the body since it was opened
                self.body.parts = {**self.parts, self.body.doc: self.body.parts[self.body.doc]}
            for n, result in zip(mine, editor.apply([edits[n] for n in mine])):
                before = results[n]
                if before and "before" in result:       # the same text in another part
                    ok = before["ok"] or result["ok"]
                    for key in ("places", "blocks", "kept", "warnings"):
                        result[key] = before[key] + result[key]
                    result["ok"] = ok
                    result.pop("error", None)
                    if not ok:
                        result["error"] = _not_found(result)
                results[n] = {**result, "index": n}
            self.parts = editor.save()
        self.frames = self._find_frames()
        for result in results:                  # found here, but only kept places there
            if result.get("kept") and result["ok"]:
                result["warnings"] = [m for m in result["warnings"] if not m.startswith("not changed in")]
                result["warnings"].append("not changed in " + ", ".join(result["kept"]))
        return results

    def save(self):
        return dict(self.parts)


def _read_edits(edits):
    if isinstance(edits, (str, bytes)):
        text = edits.decode("utf-8-sig") if isinstance(edits, bytes) else edits
        fenced = re.fullmatch(r"\s*```\w*\s*\n(.*)\n\s*```\s*", text, re.S)
        try:
            edits = json.loads(fenced.group(1) if fenced else text)
        except json.JSONDecodeError as error:
            raise EditError("the edits are not valid JSON: %s" % error)
    version = None
    if isinstance(edits, dict):
        version, edits = edits.get("doc"), edits.get("edits")
    if not isinstance(edits, list):
        raise EditError("the edits must be a list")
    return edits, version
