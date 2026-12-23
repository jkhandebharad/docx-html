# Code map

All code is in `docx_html/`. The only dependency is `lxml`.

## Modules

| File | Role |
|---|---|
| `package.py` | Reads and writes the Word zip file; follows relationships between parts |
| `xmljson.py` | Exact XML ↔ JSON. The safety net: any element without a mapping is carried as JSON |
| `css.py` | Word property elements (`w:rPr`, `w:pPr`, `w:tcPr`, ...) ↔ inline CSS |
| `styles_part.py` | `styles.xml` ↔ the editable CSS block |
| `styles_css.py` | The display-only stylesheet that makes the HTML look like the document in a browser |
| `to_html.py` | Exact copy: Word file → HTML |
| `to_docx.py` | Exact copy: HTML → Word file |
| `compare.py` | Compares two Word files part by part, as XML |
| `plain.py` | Plain mode in both directions |
| `loose.py` | Helpers for HTML written by a model: remarks, `<style>` blocks, list definitions |
| `check.py` | The text check and `check_document` |
| `__main__.py` | The command line |
| `server.py`, `ui.py` | The local web page and its two endpoints |

## How exact copy works

```
Word file ──read_docx──▶ parts ──docx_to_html──▶ one HTML file
                                                    │
Word file ◀─write_docx── parts ◀──html_to_docx─────┘
```

`to_html.py` walks `word/document.xml` and writes each element at the best
level it can: real HTML and CSS, a readable `--w-*` property, or exact JSON.
Headers, footers and notes are written inside the page. Every other part is
embedded as it is. `to_docx.py` reverses each step.

## How plain mode works

Plain mode is built on top of exact copy.

**Word → plain HTML** (`docx_to_plain_html`):

1. `_simplify` rewrites a copy of the body into a simpler document: tracked
   changes accepted, fields and content controls replaced by their text,
   borders made regular, special characters made into text, text boxes and
   shapes taken out and numbered.
2. The exact-copy converter turns that into HTML.
3. Everything that is not HTML and CSS is stripped: embedded parts, JSON, ids.
4. The text check compares the result with the source.

**Plain HTML → Word** (`plain_html_to_docx`):

1. `clean_model_output` removes a code fence and remarks.
2. `apply_style_blocks` moves `<style>` rules onto the elements as inline CSS.
3. `_Builder` reads the free-form HTML and rewrites it into the strict shape
   the exact-copy converter writes: paragraphs, spans, tables. It resolves
   classes against the template, creates lists, places numbered objects and
   collects warnings.
4. The exact-copy converter (`dec_blocks`) turns that shape into Word XML.
5. `_finish` tidies the result, and the template's page setups are put back.
6. The text check compares the result with the HTML.

## Where to change things

| To | Look at |
|---|---|
| Map a Word property to real CSS | A codec in `css.py`; both modes gain it |
| Read another CSS property or HTML tag from a model | `_Builder.decls`, `_Builder.blocks` and `IMPLIED` in `plain.py` |
| Handle a Word construct plain mode drops | `_simplify` in `plain.py` |
| Change what the text check ignores | `APART` and `HTML_APART` in `check.py` |
| Change the list formats | `OL_TYPES` and `Numbering` in `loose.py` |
| Add a scenario | `tests/test_llm_edits.py` |
