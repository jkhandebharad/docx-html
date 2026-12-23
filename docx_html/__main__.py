"""Command line: python -m docx_html {to-html,to-docx,roundtrip,check} ..."""
import argparse
import os
import sys

from . import (check_document, compare_packages, coverage_report, docx_to_html, docx_to_plain_html,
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
    p = sub.add_parser("serve", help="open a local web page for converting files")
    p.add_argument("--port", type=int, default=8765)
    args = ap.parse_args(argv)

    if args.cmd == "serve":
        from .server import serve
        serve(args.port)
        return 0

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
