# The run on 65 real documents

The converter was run on 65 Word files from legal practice: demand letters,
summonses and complaints, petitions, and bills of particulars. 29 of the 65
are distinct files; the rest are copies.

The files are not in this repository and are not named here, because they are
real client documents.

## Result

| Check | Before the fixes | After the fixes |
|---|---|---|
| Exact copy, every part identical | 65 of 65 | 65 of 65 |
| Plain mode, all text comes through | 33 of 65 | 65 of 65 |
| Plain mode notes and warnings | not counted | none |
| `python -m docx_html check` | did not exist | 0 files with problems |

Exact copy never lost anything. Every problem was in plain mode.

## What plain mode was losing

"Losing" means the text was in the Word file and not in the plain HTML, so a
model editing the HTML would never see it, and the rebuilt Word file would not
have it.

### 1. Text boxes dropped

Six distinct files. The caption of a court paper (court name, parties, index
number) was drawn as a text box. Plain mode skipped every drawing, and the
text inside went with it. One file went from 180 paragraphs to 175.

**Fix:** text boxes are numbered and written as
`<div class="docx-textbox" data-object="N">` with their text inside. See
[modes/text-boxes-and-shapes.md](../modes/text-boxes-and-shapes.md).

### 2. Typed tabs lost

Three distinct files. A tab character sat inside the text itself, not as
Word's tab element. HTML collapses it to a space, so columns lined up with
tabs ran together.

**Fix:** a tab inside text becomes a real tab before conversion.

### 3. The whole body dropped

One file. Its generator declared the same XML prefix again on every paragraph
with a different meaning. Plain mode could not write those paragraphs as HTML,
and the entire body came out empty.

**Fix:** the prefixes are tidied before conversion.

### 4. Symbols and special characters

Symbols from a symbol font, non-breaking hyphens and carriage returns were
left out.

**Fix:** each becomes its character; a symbol keeps its font.

### 5. Shapes and floating pictures

Lines, rectangles and floating pictures were dropped without a note.

**Fix:** each is numbered and pointed at with `class="docx-object"`, and
copied from the template on the way back.

### 6. Borders and cell padding

Paragraph borders, table borders written in less common forms, and cell
padding were left out of the HTML. No text was lost, but the look changed.

**Fix:** borders and padding are real CSS in both modes.

## Will this happen again with other files?

Yes, it can. 29 distinct files is a small sample of what Word can produce.
Constructs not seen yet include, for example, charts with text, SmartArt,
form fields, embedded spreadsheets and right-to-left text.

That is the reason for the [text check](text-check.md). It runs after every
plain conversion and reports any paragraph that did not come through, whatever
the cause. Run `python -m docx_html check` on each new batch of documents
before trusting it.

## Second pass

Converting to plain HTML and back, then to plain HTML again, gave identical
HTML for 45 of 65 files. The other 20 differ in three known, small ways, listed
in [modes/plain-html.md](../modes/plain-html.md). The text is the same in all
65.
