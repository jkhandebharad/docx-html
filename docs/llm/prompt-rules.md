# Rules for a model that writes or edits documents

The flow is:

1. Convert the Word file to plain HTML.
2. Give the HTML to the model with the request.
3. Convert the model's HTML back, with the original Word file as the template.
4. Show the warnings to the person who asked.

The converter reads ordinary HTML, so the model does not have to copy an exact
shape. A prompt still has to rule out what HTML cannot express. The rules
below are the ones the 78 scenarios showed to be needed.

## Rules to put in the prompt

**Answer with HTML only.** No code fence, no sentence before or after. The
converter removes these and warns, but a remark it does not recognise could
end up in the document.

**Keep what you were given.** Keep every `class`, `data-list` and
`data-object` attribute on text you do not change. Do not invent class names;
use only the classes already in the document, and write other formatting as
inline `style`.

**Do not touch the header or footer.** They come from the template. A
`<header>` or `<footer>` in the answer is ignored, with a warning.

**Do not write footnotes.** A superscript number with a note paragraph stays
plain text; no warning is possible. Put the note in the text in brackets, or
tell the user that footnotes have to be added in Word.

**Do not write a table of contents.** Only its heading would appear, with no
warning.

**Do not change the page.** Page size, orientation, margins and columns come
from the template. A landscape page for a wide table cannot be asked for in
HTML. Make the table narrower.

**Do not write page numbers.** "Page X of Y" needs a field, which the HTML
cannot create. Page numbers belong in the template's footer.

**Embed pictures.** Use `<img src="data:image/png;base64,...">`. A picture
given by URL is not fetched.

**Do not use `float` or `position`.** To put two things side by side, use a
table without borders. For a date on the right, use `text-align:right`.

**Show changes with `<del>` and `<ins>`** when the user asks for a redline.
They become tracked changes in Word. Use `<s>` only when the user wants
struck-through text that stays in the document.

**Use `<ol>` and `<ul>` for lists.** Each `<ol>` starts at 1. Use `start="5"`
to continue a number and `type="a"` for letters. Numbers typed as text
("1. First") stay text and do not renumber.

**Leave text boxes in place.** Change the text inside a
`<div class="docx-textbox">` if asked, and keep its `data-object` number.

## Requests that need a person's decision

Some requests cannot be met through HTML. The model should say so, not attempt
them:

- "Add a footnote citing the case"
- "Add a table of contents"
- "Put this exhibit on a landscape page"
- "Change the footer to say CONFIDENTIAL"
- "Add page numbers"

## Reports for a lead attorney or managing partner

A status report, a damages summary or a deadline table is a new document, so
the firm's letterhead file is the right template. These work:

- Tables with a bold header row that repeats on each page (`<thead>`)
- Right-aligned amounts and a bold total row
- Coloured status cells (`background-color` on a `<td>`)
- Column widths in percent or inches
- A caption above the table
- A page break before each section (`page-break-before:always`)

Charts do not work unless the model supplies them as an embedded picture.

## After the conversion

Read the warnings. An empty list means every block of text in the HTML reached
the document. It does not mean the layout is as intended, so a person should
open the file before it is sent.
