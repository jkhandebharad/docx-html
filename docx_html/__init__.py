"""Lossless DOCX <-> HTML conversion."""
from .check import check_document
from .compare import compare_packages
from .edits import INSTRUCTIONS, EditError, Editor, WholeDocument
from .package import read_docx, write_docx
from .plain import docx_to_plain_html, plain_html_to_docx
from .to_docx import html_to_docx
from .to_html import docx_to_html

__all__ = ["read_docx", "write_docx", "docx_to_html", "html_to_docx",
           "compare_packages", "coverage_report", "docx_to_plain_html",
           "plain_html_to_docx", "check_document", "Editor", "WholeDocument", "EditError", "INSTRUCTIONS"]


def coverage_report(stats):
    """How much of the document is real HTML/CSS versus carried through."""
    total = max(stats.total, 1)
    native = stats.total - stats.custom - stats.json
    lines = [
        "elements in converted parts: %d" % stats.total,
        "  real HTML/CSS:            %6d  (%.1f%%)" % (native, 100 * native / total),
        "  --w-* custom properties:  %6d  (%.1f%%)" % (stats.custom, 100 * stats.custom / total),
        "  carried as JSON:          %6d  (%.1f%%)" % (stats.json, 100 * stats.json / total),
    ]
    if stats.json_tags:
        top = ", ".join("%s x%d" % kv for kv in stats.json_tags.most_common(12))
        lines.append("  JSON fallbacks by tag: " + top)
    return "\n".join(lines)
