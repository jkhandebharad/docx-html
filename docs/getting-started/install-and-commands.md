# Install and commands

## Install

Python 3.10 or later is needed.

```bash
pip install -e ".[dev]"
```

The only runtime dependency is `lxml`. The `dev` extra adds `pytest` and
`python-docx`, which the tests use.

## Commands

Every command is run as `python -m docx_html <command>`.

| Command | What it does |
|---|---|
| `to-html in.docx out.html` | Exact copy: the whole Word file as one HTML file |
| `to-html --plain in.docx out.html` | Plain HTML: body only, as HTML and CSS |
| `to-docx out.html back.docx` | Exact-copy HTML back to a Word file |
| `to-docx --template t.docx body.html new.docx` | Plain HTML back to a Word file, using `t.docx` as the template |
| `roundtrip in.docx [more.docx ...]` | Exact copy there and back, then compares every part |
| `check path [more paths ...]` | Tries both modes on files or folders and reports what did not come through |
| `serve [--port 8765]` | Opens the local web page |

### What each command prints

- `to-html` (exact copy) prints how much of the document became real HTML and
  CSS, how much is readable custom properties, and how much is carried as JSON.
- `to-html --plain` prints a `note:` line for anything left out of the HTML.
- `to-docx --template` prints a `warning:` line for anything in the HTML that
  was not understood or did not reach the document.
- `roundtrip` prints `LOSSLESS` or the number of differences for each file, and
  exits with 1 if any file differs.
- `check` prints `ok` or `PROBLEM` for each file with the reason, then a count,
  and exits with 1 if any file has a problem.

`to-docx` without `--template` on a plain HTML file stops with an error and
asks for the template.

## From Python

```python
from docx_html import (read_docx, write_docx, docx_to_html, html_to_docx,
                       docx_to_plain_html, plain_html_to_docx, check_document)

parts = read_docx("letter.docx")

# exact copy
html, stats = docx_to_html(parts)
rebuilt, warnings = html_to_docx(html)

# plain HTML
html, notes = docx_to_plain_html(parts)
rebuilt, warnings = plain_html_to_docx(html, read_docx("template.docx"))
write_docx(rebuilt, "new-letter.docx")

# both modes, with every problem found
problems = check_document(parts)
```

`notes` and `warnings` are lists of sentences. An empty list means nothing was
left out. Show them to whoever asked for the conversion; they are the only
signal that something did not come through.

## Older formats

`.doc`, `.rtf`, `.odt` and `.wpd` files are first converted to `.docx` by
LibreOffice, or by macOS `textutil` for `.doc`, `.rtf` and `.odt`. That first
step is not an exact copy. Everything after it is.
