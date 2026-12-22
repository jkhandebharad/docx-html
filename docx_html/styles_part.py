"""styles.xml <-> an editable CSS block.

Each w:style becomes a group of rules; this block is the source of truth for
styles and converts back to styles.xml:

    .Heading1 {                      the style itself: id, type, name, basedOn, ...
      --w-@:{"w:type":"paragraph","w:styleId":"Heading1"};
      --w-name-val:heading 1;
      --w-basedOn-val:Normal;
    }
    .Heading1::paragraph { margin-top:24pt; ... }      its w:pPr
    .Heading1::run { font-size:14pt; color:#2F5496; }  its w:rPr

The block has type "text/x-docx-styles" so browsers do not apply it directly
(Word styles inherit through basedOn, which CSS classes cannot express); the
separate <style data-derived="styles"> block is the resolved, display version.
"""
import re

from lxml import etree

from .css import decode_bag, encode_bag
from .xmljson import from_json, jdump, parser, shell_json, to_json, w

PRS = [("pPr", "p", "paragraph"), ("rPr", "r", "run"), ("tblPr", "tbl", "table"),
       ("trPr", "tr", "row"), ("tcPr", "tc", "cell")]
PR_TAGS = [w(name) for name, _kind, _label in PRS]
TBL_STYLE_PR = w("tblStylePr")
STYLE_ID = re.compile(r"[A-Za-z_][A-Za-z0-9_-]*")


def _layout_ok(style, ns):
    """Property elements must sit together, in order, before any w:tblStylePr."""
    kids = list(style)
    prs = [k for k in kids if k.tag in PR_TAGS]
    order = [PR_TAGS.index(k.tag) for k in prs]
    if order != sorted(set(order)) or any(k.nsmap != ns for k in prs):
        return False
    tail_from = kids.index(prs[-1]) + 1 if prs else next(
        (i for i, k in enumerate(kids) if k.tag == TBL_STYLE_PR), len(kids))
    if prs and kids.index(prs[-1]) - kids.index(prs[0]) != len(prs) - 1:
        return False
    head_end = kids.index(prs[0]) if prs else tail_from
    return (all(k.tag == TBL_STYLE_PR for k in kids[tail_from:])
            and not any(k.tag == TBL_STYLE_PR for k in kids[:head_end]))


def _block(selector, body):
    lines = "".join("  %s;\n" % d for d in body.split(";") if d)
    return "%s {\n%s}\n" % (selector, lines)


def encode(data, stats):
    """Returns (root json, css text) or None if the part must stay verbatim."""
    try:
        root = etree.fromstring(data, parser())
    except etree.XMLSyntaxError:
        return None
    if root.tag != w("styles"):
        return None
    ns = root.nsmap
    shell = shell_json(root)
    css, used, in_run = [], set(), False
    for child in root:
        if child.tag != w("style"):
            shell.append(to_json(child, ns))
            in_run = False
            continue
        if child.nsmap != ns or not _layout_ok(child, ns):
            return None
        if not in_run:
            if None in shell:
                return None             # styles are not contiguous
            shell.append(None)
            in_run = True
        style_id = child.get(w("styleId")) or ""
        name = style_id if STYLE_ID.fullmatch(style_id) and style_id not in used \
            else "style-%d" % (len(used) + 1)
        used.add(name)
        prs = [k for k in child if k.tag in PR_TAGS]
        css.append(_block("." + name, encode_bag(child, "style", stats, prs)))
        for pr in prs:
            _n, kind, label = PRS[PR_TAGS.index(pr.tag)]
            css.append(_block(".%s::%s" % (name, label), encode_bag(pr, kind, stats)))
        css.append("\n")
    text = "".join(css)
    if "]]>" in text:
        return None
    stats.total += sum(1 for _ in root.iter())
    return shell, text


def parse_rules(text):
    """[(selector, body)] with braces inside JSON values and strings respected."""
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.S)
    out, i = [], 0
    while True:
        start = text.find("{", i)
        if start < 0:
            return out
        depth, k, quoted = 1, start + 1, False
        while k < len(text) and depth:
            c = text[k]
            if quoted:
                if c == "\\":
                    k += 1
                elif c == '"':
                    quoted = False
            elif c == '"':
                quoted = True
            elif c == "{":
                depth += 1
            elif c == "}":
                depth -= 1
            k += 1
        out.append((text[i:start].strip(), text[start + 1:k - 1]))
        i = k


def decode(shell, text, warn):
    """Rebuild the styles.xml root element."""
    labels = {label: (name, kind) for name, kind, label in PRS}

    def fill(parent, scope):
        styles, last = {}, None
        for selector, body in parse_rules(text):
            base, _sep, label = selector.partition("::")
            if not label:
                style = etree.SubElement(parent, w("style"))
                decode_bag(body, "style", style, scope, warn)
                styles[base] = last = style
            elif base in styles and label in labels:
                name, kind = labels[label]
                style = styles[base]
                pr = etree.SubElement(style, w(name))
                decode_bag(body, kind, pr, scope, warn)
                first_tail = next((k for k in style if k.tag == TBL_STYLE_PR), None)
                if first_tail is not None:
                    first_tail.addprevious(pr)
            else:
                warn.append("ignored style rule %s" % selector)
        return last

    if None not in shell:
        shell = shell + [None]
    return from_json(shell, None, {}, fill)


__all__ = ["encode", "decode", "jdump"]
