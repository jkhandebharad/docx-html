"""Command line: python -m docx_html {to-html,to-docx,roundtrip} ..."""
import argparse
import sys

from . import (compare_packages, coverage_report, docx_to_html, html_to_docx,
               write_docx)
from .package import load as read_docx


def main(argv=None):
    ap = argparse.ArgumentParser(prog="docx_html", description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("to-html", help="convert a .docx to a self-contained .html")
    p.add_argument("docx")
    p.add_argument("html")
    p = sub.add_parser("to-docx", help="convert that .html (edited or not) back to .docx")
    p.add_argument("html")
    p.add_argument("docx")
    p = sub.add_parser("roundtrip", help="docx -> html -> docx, then compare every part")
    p.add_argument("docx", nargs="+")
    p = sub.add_parser("serve", help="open a local web page for converting files")
    p.add_argument("--port", type=int, default=8765)
    args = ap.parse_args(argv)

    if args.cmd == "serve":
        from .server import serve
        serve(args.port)
        return 0

    if args.cmd == "to-html":
        text, stats = docx_to_html(read_docx(args.docx))
        with open(args.html, "w", encoding="utf-8") as f:
            f.write(text)
        print(coverage_report(stats))
        return 0
    if args.cmd == "to-docx":
        with open(args.html, "rb") as f:
            parts, warnings = html_to_docx(f.read())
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


if __name__ == "__main__":
    sys.exit(main())
