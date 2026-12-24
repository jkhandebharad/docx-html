# What does not work

## Fails with no warning

These three cannot be detected. Nothing in the HTML says what the model meant,
so the converter sees ordinary text. A prompt has to rule them out; see
[prompt-rules.md](prompt-rules.md).

| Request | What the model writes | What you get |
|---|---|---|
| Footnote | A superscript number and a note paragraph | Plain text; no footnote |
| Table of contents | A heading and a list of titles | Plain text; no page numbers, nothing updates |
| Landscape page | A wide `<div>` | The template's page, unchanged |

## Fails with a warning

| Request | What you get | Warning |
|---|---|---|
| Picture by URL | No picture | "an image was left out: only embedded ... images" |
| "Page X of Y" | The word "Page" with no number | The page-number class is not in the template |
| Header or footer in the HTML | The template's header and footer | "the header and footer come from the template" |
| `float`, `position` | Text in its normal place | "CSS property float is not supported here" |
| Two columns with flex, grid or `columns` | One part under the other | "side-by-side layout ... is not supported" |
| A class the template does not have | The default look | 'style "X" is not in the template' |
| Other CSS with no Word form, such as `letter-spacing` | Ignored | "CSS property ... is not supported here" |

## Limits of plain mode itself

- **Footnotes and endnotes in the source:** the mark is left out of the HTML
  and listed in the notes. The note text is not in plain HTML.
- **Comments:** not in plain HTML.
- **Tracked changes in the source:** accepted on the way out. The HTML shows
  the final text.
- **Fields:** a date field or a cross-reference becomes its current text.
- **Charts and SmartArt:** kept as numbered objects that cannot be edited.
- **New text boxes or shapes:** cannot be created from HTML. Only the ones in
  the template can be placed.
- **New named styles:** cannot be created from HTML.
- **Page setup:** cannot be changed from HTML.

## Not verified

- No result has been opened in Microsoft Word. The checks read the XML and
  open the file with python-docx.
- The text check proves the words came through. It does not prove that
  formatting or layout did.
- Tracked changes carry the author "Assistant" and no date.
- Relative font sizes (`em`, `%`) assume a 12pt base.

## Readability of plain HTML

Some Word formatting is written as a custom property such as
`--w-spacing-line` where real CSS exists. It converts back correctly, but a
model is less likely to write it. The list is in
[internals/open-work.md](../internals/open-work.md).
