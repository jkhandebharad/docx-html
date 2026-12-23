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

Full documentation is in [docs/](docs/README.md).

Prefer a page to a terminal? `python -m docx_html serve` opens a local
upload-and-download UI at http://127.0.0.1:8765 for both directions.

## Plain HTML mode (for editing and for AI models)

The lossless HTML carries the whole Word package, so it is full of data a
person or a model should never have to write. Plain mode gives only the body
as HTML and CSS, and takes everything else from a template `.docx`:

```bash
python -m docx_html to-html --plain letter.docx letter.html
# edit letter.html, or have a model write a new one in the same shape
python -m docx_html to-docx --template letter.docx letter.html new-letter.docx
```

- **In the HTML:** paragraphs, runs, tables, lists (`data-list`), tab stops,
  page breaks, links and embedded images, with classes for the template's
  styles and inline CSS for direct formatting. No JSON, no ids, no parts.
- **From the template, unchanged:** header, footer, page size and margins,
  styles, theme, numbering, settings.
- **Free-form HTML works too:** `<h1>`, `<b>`, `<i>`, `<ul>`, `<a>`, `<table>`,
  CSS in px, named colours. Anything not understood is reported, not guessed.

Plain mode is not an exact copy. Tracked changes are accepted, content
controls and fields become their text, floating images become inline, and
content with no plain form yet (footnote marks, shapes) is left out and
listed. Classes and list ids refer to the template, so use a template that has
them.

Text boxes, shapes, floating pictures and equations have no plain HTML form,
so plain mode numbers them in document order and the HTML only points at them:

```html
<div class="docx-textbox" data-object="1"><p>Index No. 123</p></div>
<span class="docx-object" data-object="2"></span>
```

Going back, object 1 and 2 are copied from the template. The text inside a
`docx-textbox` is editable and replaces the text of that box; a `docx-object`
is placed as it is in the template. If the template has no object with that
number, the text is kept as ordinary paragraphs and a warning says so.

### HTML written by a model

The way back also reads ordinary HTML, so a model does not have to copy our
exact shape. `tests/test_llm_edits.py` holds 78 requests a lawyer might make,
each as the HTML a model would write. What is understood:

- Inline CSS, `<style>` blocks (tag, `.class`, `#id` and descendant
  selectors), and old attributes such as `align`, `bgcolor` and `border="1"`
- `<del>` / `<ins>` become real tracked changes; `<s>` is strike-through
- `<ol>` restarts at 1 each time and honours `start` and `type`; nested lists
  become levels; list definitions are created if the template has none
- Tables: `colspan`, `rowspan`, `<th>` bold, `<thead>` as a repeating header
  row, `<caption>`, widths in % or lengths, cell alignment and colours
- Page breaks from `page-break-before`, `break-after` or `<br class="page-break">`
- A code fence or a remark around the HTML is left out, with a warning

A prompt still has to rule out what HTML cannot express: footnotes, a table
of contents, page orientation, and edits to the header or footer (those come
from the template).

### Checking new documents

Word files can hold things this project has not met yet, so every plain
conversion is followed by a text check: the text of the document is compared
with the text of the HTML (and, going back, the text of the HTML with the
text of the new document). Anything that did not come through is added to the
notes or warnings, with the start of the first affected paragraph.

To try a whole batch before relying on it:

```bash
python -m docx_html check path/to/folder
```

Each file is run through both modes and listed as `ok` or `PROBLEM` with the
reason; the command exits with 1 if any file has a problem.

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
- Footnotes, endnotes and comments as `<section class="docx-notes">`
- Paragraphs, runs, text, tabs, breaks, tables, rows, cells
- Hyperlinks, tracked changes (`<ins>` / `<del>`), content controls, simple fields
- Paragraph, character and table styles as `class`
- Bold, italic, colour, size, font, underline, highlight, caps, super/subscript
- Alignment, spacing, line height, indents, tab stops (`--w-tabs`), shading
- Cell and table widths, borders (`border-top:0.5pt solid #000000`)
- **styles.xml as an editable CSS block** (`<style type="text/x-docx-styles">`):
  `.Heading1 {…}`, `.Heading1::paragraph {…}`, `.Heading1::run {…}`.
  Edit it and the change lands in styles.xml.
- Legacy input (`.doc`, `.rtf`, `.odt`, `.wpd`) is converted to `.docx` first by
  LibreOffice, or by macOS `textutil` for `.doc`/`.rtf`/`.odt`. That first step
  is not lossless; everything after it is.

Display only (derived, regenerated on each conversion, ignored on the way
back): the `<style data-derived>` blocks, list bullets and numbers, image
`src`/size, `colspan`, `data-list`.

All remaining parts (theme, numbering, settings, media) are embedded verbatim
and restored byte for byte.

## Not native yet

Theme and numbering definitions as editable CSS, conditional table formatting
(`w:tblStylePr`), cell margins, images and drawings as editable HTML, complex
fields, vertical cell merges, tab-stop rendering, document defaults.
