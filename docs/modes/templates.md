# Templates

Plain HTML holds only the body. Converting it to a Word file needs a second
file, the template, which is any `.docx`.

```bash
python -m docx_html to-docx --template template.docx body.html new.docx
```

## What comes from where

| From the template, unchanged | From the HTML |
|---|---|
| Header and footer | Every paragraph, table, list and picture of the body |
| Page size, margins, orientation, columns | Direct formatting: bold, colour, size, alignment, indents, borders |
| Styles (`Heading1`, `BodyText`, ...) | Which style each paragraph uses (`class`) |
| Theme, fonts, default text size | |
| List definitions | Which list and level each paragraph uses |
| Text boxes and shapes | Where each one sits, and the text of each text box |
| Settings | |

The body of the template is thrown away; its page setups are kept.

- HTML that came from plain mode has one `<div class="docx-section">` for each
  section of the document. On the way back, each one gets the page setup of
  the template's section in the same position.
- HTML written freely, with no such `div`, becomes one section with the page
  setup of the template's first section.

The width and padding written on a `docx-section` are for display in a
browser. Changing them does not change the page.

## Using a small template for a larger document

A template with one heading and one paragraph is enough to build a document
with tables, colours, lists and signature blocks. This was tried:

| Added in the HTML | Result |
|---|---|
| A table with borders and coloured cells | Works; borders and colours are written directly on the table |
| Text colour, bold, sizes, alignment | Works |
| Bulleted and numbered lists | Works; list definitions are created if the template has none |
| A class the template has, such as `Heading2` | Works |
| A class the template does not have | The text is kept without that style, and a warning names the class |
| `float`, `letter-spacing` and other CSS with no Word form | Ignored, with a warning |

So content and layout can be added freely. What cannot be added from the HTML
is a named style. If the HTML says `class="Quote"` and the template has no
`Quote` style, the paragraph falls back to the default look. Two ways round
that:

- Use a template that has every style your documents use.
- Have the model write the formatting inline (`style="margin-left:0.5in;
  font-style:italic"`) and not as a class.

## Choosing a template

- Use the firm's own letter or pleading file. Its header, footer and styles
  are then the firm's.
- When a model edits an existing document, use that document as its own
  template. Every class, list and object number in the HTML then exists.
- Relative text sizes (`em`, `%`) are worked out against 12pt, not against the
  template's body size.
