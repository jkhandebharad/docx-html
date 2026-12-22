# docx-html

Lossless DOCX ↔ HTML. A `.docx` becomes one self-contained `.html` file whose
structure and inline CSS describe the document; that HTML converts back to a
`.docx` with nothing lost, and edits made in the HTML carry through.

```bash
pip install -e ".[dev]"
python -m docx_html to-html   in.docx  out.html
python -m docx_html to-docx   out.html back.docx
python -m docx_html roundtrip in.docx          # proves it: compares every part
pytest
```

## How it stays lossless

Every OOXML construct is written to HTML at one of three levels. All three are
exactly invertible, so a missing mapping costs readability, never data.

| Level | Example |
|---|---|
| Real HTML/CSS | `<w:b/>` → `font-weight:bold`, `w:pgMar` → `padding-*` on the section div |
| Readable custom property | `<w:keepNext/>` → `--w-keepNext:1` |
| Exact JSON | anything not mapped yet → `<x-ml data-x="[...]">` or `--w-name:[...]` |

`roundtrip` prints how much of a document sits at each level and which tags
still fall back to JSON. The project is finished when that list is empty.

## What is native today

- Sections as `<div class="docx-section">`, page size and margins as CSS
- Headers and footers as `<header>` / `<footer>` inside their section
- Paragraphs, runs, text, tabs, breaks, hyperlinks, tables, rows, cells
- Paragraph and character styles as `class`
- Bold, italic, colour, size, font, underline, highlight, caps, super/subscript
- Alignment, spacing, line height, indents, tab stops (`--w-tabs`)

Parts other than the document body, headers and footers (styles, theme,
numbering, settings, media) are embedded verbatim and restored byte for byte.
The `<style data-derived>` blocks are generated from them for display only.

## Not native yet

Styles and theme as editable CSS, numbering and lists, images, table borders
and widths, footnotes, comments, tracked changes, fields, content controls,
and legacy `.doc` input.
