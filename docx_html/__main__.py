"""Command line: python -m docx_html {to-html,to-docx,roundtrip,check,outline,find,view,edit} ..."""
import argparse
import os
import sys

from . import (INSTRUCTIONS, EditError, Editor, check_document, compare_packages, coverage_report, docx_to_html, docx_to_plain_html,
               html_to_docx, plain_html_to_docx, write_docx)
from .package import load as read_docx


def main(argv=None):
    ap = argparse.ArgumentParser(prog="docx_html", description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("to-html", help="convert a .docx to a self-contained .html")
    p.add_argument("docx")
    p.add_argument("html")
    p.add_argument("--plain", action="store_true",
                   help="write HTML and CSS only (body only); convert back with --template")
    p = sub.add_parser("to-docx", help="convert that .html (edited or not) back to .docx")
    p.add_argument("html")
    p.add_argument("docx")
    p.add_argument("--template", metavar="DOCX",
                   help="for plain HTML: the Word file that supplies header, footer, "
                        "page setup, styles and numbering")
    p = sub.add_parser("roundtrip", help="docx -> html -> docx, then compare every part")
    p.add_argument("docx", nargs="+")
    p = sub.add_parser("check", help="try both modes on Word files or folders of them and "
                                     "report anything that does not come through")
    p.add_argument("paths", nargs="+")
    p = sub.add_parser("outline", help="edit by IDs: list the sections of a Word file")
    p.add_argument("docx")
    p = sub.add_parser("find", help="edit by IDs: list the blocks that contain a text")
    p.add_argument("docx")
    p.add_argument("text")
    p = sub.add_parser("view", help="edit by IDs: compact HTML with an id on every block")
    p.add_argument("docx")
    p.add_argument("html", nargs="?", help="where to write it (default: the screen)")
    p.add_argument("--section", metavar="ID", help="only the section starting at this heading")
    p.add_argument("--first", metavar="ID", help="only from this block on")
    p.add_argument("--last", metavar="ID", help="only up to this block")
    p.add_argument("--instructions", action="store_true",
                   help="put the instructions for a language model in front")
    p = sub.add_parser("edit", help="edit by IDs: apply a JSON list of edits to a Word file")
    p.add_argument("docx")
    p.add_argument("edits", help="JSON file with the edits")
    p.add_argument("out", help="the new Word file")
    p.add_argument("--partial", action="store_true",
                   help="write the file even if some edits were rejected")
    p = sub.add_parser("serve", help="open a local web page for converting files")
    p.add_argument("--port", type=int, default=8765)
    args = ap.parse_args(argv)

    if args.cmd == "serve":
        from .server import serve
        serve(args.port)
        return 0

    if args.cmd in ("outline", "find", "view", "edit"):
        try:
            return by_ids(args)
        except EditError as error:
            print("error:", error, file=sys.stderr)
            return 2

    if args.cmd == "check":
        return check(args.paths)

    if args.cmd == "to-html" and args.plain:
        text, notes = docx_to_plain_html(read_docx(args.docx))
        with open(args.html, "w", encoding="utf-8") as f:
            f.write(text)
        for message in notes:
            print("note:", message, file=sys.stderr)
        return 0
    if args.cmd == "to-html":
        text, stats = docx_to_html(read_docx(args.docx))
        with open(args.html, "w", encoding="utf-8") as f:
            f.write(text)
        print(coverage_report(stats))
        return 0
    if args.cmd == "to-docx":
        with open(args.html, "rb") as f:
            data = f.read()
        if args.template:
            parts, warnings = plain_html_to_docx(data, read_docx(args.template))
        else:
            parts, warnings = html_to_docx(data)
            if not parts:
                print("error: this is plain HTML; pass --template FILE.docx", file=sys.stderr)
                return 2
        write_docx(parts, args.docx)
        for message in warnings:
            print("warning:", message, file=sys.stderr)
        return 0
    failed = 0
    for path in args.docx:
        original = read_docx(path)
        text, stats = docx_to_html(original)
        rebuilt, _warnings = html_to_docx(text)
        diffs = compare_packages(original, rebuilt)
        print("%s: %s" % (path, "LOSSLESS" if not diffs else "%d DIFFERENCES" % len(diffs)))
        print(coverage_report(stats))
        for d in diffs:
            print("  diff:", d)
        failed += bool(diffs)
    return 1 if failed else 0


def by_ids(args):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    doc = Editor(read_docx(args.docx))
    if args.cmd == "outline":
        for e in doc.outline():
            print("%-8s %-8s %s%s" % (e["id"], e["last"], "  " * ((e["level"] or 1) - 1),
                                      " ".join(filter(None, [e["num"], e["text"]]))))
        return 0
    if args.cmd == "find":
        for e in doc.find(args.text):
            print("%-8s %s" % (e["id"], e["text"]))
        return 0
    if args.cmd == "view":
        text = doc.view(args.first, args.last, args.section)
        if args.instructions:
            text = INSTRUCTIONS + "\n" + text
        if args.html:
            with open(args.html, "w", encoding="utf-8") as f:
                f.write(text)
        else:
            print(text)
        return 0
    with open(args.edits, "rb") as f:
        results = doc.apply(f.read())
    for r in results:
        print("%s  %s %s" % ("ok      " if r["ok"] else "REJECTED", r["action"],
                             r["id"] or "in %d place(s)" % r.get("places", 0)))
        for key, mark in (("error", ""), ("before", "- "), ("after", "+ ")):
            if r.get(key):
                print("    " + mark + r[key].replace("\n", "\n    " + mark))
        for message in r.get("warnings", ()):
            print("    warning: " + message)
    failed = sum(not r["ok"] for r in results)
    if failed and not args.partial:
        print("%d edit(s) rejected; nothing was written" % failed, file=sys.stderr)
        return 1
    write_docx(doc.save(), args.out)
    return 1 if failed else 0


def check(paths):
    files = []
    for path in paths:
        if os.path.isdir(path):
            for folder, _dirs, names in sorted(os.walk(path)):
                files += [os.path.join(folder, n) for n in sorted(names)
                          if n.lower().endswith((".docx", ".docm", ".dotx"))
                          and not n.startswith("~$")]
        else:
            files.append(path)
    bad = 0
    for path in files:
        try:
            problems = check_document(read_docx(path))
        except Exception as error:      # one unreadable file must not stop the batch
            problems = ["could not be converted: %s: %s" % (type(error).__name__, error)]
        if problems:
            bad += 1
            print("PROBLEM  %s" % path)
            for message in problems:
                print("    " + message)
        else:
            print("ok       %s" % path)
    print("%d file(s) checked, %d with problems" % (len(files), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
