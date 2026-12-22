"""Exact XML <-> JSON codec.

This is the safety net of the whole project: any OOXML element that does not
yet have a native HTML/CSS mapping is carried through as JSON, so nothing is
ever dropped. An element is encoded as

    ["w:tag", {"w:attr": "value", "#ns": {...}}, child, "text", child, ...]

where children are nested arrays, strings are text/tail, and ``None`` marks a
"hole" that the caller fills with natively converted content.
"""
import json

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
XML_SPACE = "{%s}space" % XML_NS


def w(local):
    return "{%s}%s" % (W, local)


def parser():
    return etree.XMLParser(remove_comments=True, remove_pis=True,
                           resolve_entities=False, huge_tree=True)


def jdump(obj):
    return json.dumps(obj, ensure_ascii=False, separators=(",", ":"))


def split(clark):
    if clark[0] == "{":
        uri, local = clark[1:].split("}")
        return uri, local
    return None, clark


def qtag(el):
    local = etree.QName(el).localname
    return "%s:%s" % (el.prefix, local) if el.prefix else local


def attrs_json(el):
    out = {}
    nsmap = None
    for key, value in el.attrib.items():
        uri, local = split(key)
        if uri is None:
            out[local] = value
        elif uri == XML_NS:
            out["xml:" + local] = value
        else:
            if nsmap is None:
                nsmap = el.nsmap
            prefix = next(p for p, u in nsmap.items() if u == uri and p)
            out["%s:%s" % (prefix, local)] = value
    return out


def shell_json(el, parent_ns=None):
    """The element without its children: [tag, attrs]."""
    attrs = {}
    diff = {k or "": v for k, v in el.nsmap.items()
            if parent_ns is None or parent_ns.get(k) != v}
    if diff:
        attrs["#ns"] = diff
    attrs.update(attrs_json(el))
    return [qtag(el), attrs]


def to_json(el, parent_ns=None, hole=None):
    out = shell_json(el, parent_ns)
    ns = el.nsmap
    if el.text:
        out.append(el.text)
    for child in el:
        out.append(None if hole is not None and hole(child) else to_json(child, ns, hole))
        if child.tail:
            out.append(child.tail)
    return out


def scope_of(el):
    return {k or "": v for k, v in el.nsmap.items()}


def resolve(name, scope, is_attr=False):
    """Prefixed name -> Clark name, using a prefix->uri scope."""
    if ":" in name:
        prefix, local = name.split(":", 1)
        if prefix == "xml":
            return "{%s}%s" % (XML_NS, local)
        return "{%s}%s" % (scope[prefix], local)
    if is_attr or not scope.get(""):
        return name
    return "{%s}%s" % (scope[""], name)


def from_json(data, parent, scope, fill_hole=None):
    attrs = dict(data[1])
    local_ns = attrs.pop("#ns", None)
    nsmap = None
    if local_ns:
        scope = {**scope, **local_ns}
        nsmap = {(k or None): v for k, v in local_ns.items()}
    tag = resolve(data[0], scope)
    if parent is None:
        el = etree.Element(tag, nsmap=nsmap)
    else:
        el = etree.SubElement(parent, tag, nsmap=nsmap)
    for key, value in attrs.items():
        el.set(resolve(key, scope, True), value)
    last = None
    for item in data[2:]:
        if isinstance(item, str):
            if last is None:
                el.text = (el.text or "") + item
            else:
                last.tail = (last.tail or "") + item
        elif item is None:
            last = fill_hole(el, scope)
        else:
            last = from_json(item, el, scope, fill_hole)
    return el
