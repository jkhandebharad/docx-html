# Exact copy

```bash
python -m docx_html to-html in.docx out.html
python -m docx_html to-docx out.html back.docx
python -m docx_html roundtrip in.docx
```

The HTML holds the whole Word file: the body, headers, footers, footnotes,
styles, and every other part. Converting back gives a Word file whose parts
hold the same XML as the original. `roundtrip` proves this for a file by
comparing every part.

Use this mode when the file must survive unchanged, for example to store a
Word file as HTML or to make a small, careful edit in the HTML. It is not the
mode for a model: the HTML carries data a model should not have to write. Use
[plain HTML](plain-html.md) for that.

## Three levels

Every Word element is written at one of three levels. All three convert back
exactly, so an element without a mapping costs readability and never data.

| Level | Example |
|---|---|
| Real HTML and CSS | `<w:b/>` → `font-weight:bold`; `w:pgMar` → `padding-*` on the section |
| Readable custom property | `<w:keepNext/>` → `--w-keepNext:1` |
| Exact JSON | anything not mapped yet → `<x-ml data-x="[...]">` or `--w-name:[...]` |

`to-html` and `roundtrip` print how much of a document sits at each level and
which tags still fall back to JSON.

## What is real HTML and CSS today

- Sections as `<div class="docx-section">`, with page size and margins as CSS
- Headers and footers as `<header>` and `<footer>` inside their section
- Footnotes, endnotes and comments as `<section class="docx-notes">`
- Paragraphs, runs, text, tabs, breaks, tables, rows, cells
- Hyperlinks, tracked changes (`<ins>`, `<del>`), content controls, simple fields
- Paragraph, character and table styles as `class`
- Bold, italic, colour, size, font, underline, highlight, caps, superscript,
  subscript
- Alignment, spacing, line height, indents, tab stops (`--w-tabs`), shading
- Cell and table widths
- Borders of paragraphs, tables and cells, including "no border" and the
  space between a paragraph border and its text
- Cell padding
- `styles.xml` as an editable CSS block
  (`<style type="text/x-docx-styles">`): `.Heading1 {…}`,
  `.Heading1::paragraph {…}`, `.Heading1::run {…}`. An edit there lands in
  `styles.xml`.

Theme, numbering, settings and media are embedded as they are and restored
byte for byte.

## Display only

These are produced fresh on each conversion and ignored on the way back:
the `<style data-derived>` blocks, list bullets and numbers, image `src` and
size, `colspan`, `data-list`.

## What still falls back to JSON

See [internals/open-work.md](../internals/open-work.md) for the list with
counts from the sample run.
