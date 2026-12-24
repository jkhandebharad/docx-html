# Open work

Counts on this page come from the run on 65 real documents (29 distinct). See
[testing/sample-run.md](../testing/sample-run.md).

## 1. Plain HTML: custom properties that should be real CSS

These convert back correctly, but they are written as `--w-*` properties. A
model is unlikely to write them, and a browser does not show them. The way
back already reads the real CSS for several of them (`line-height`,
`line-through`, `small-caps`, row `height`, `vertical-align`); the way out
does not write it yet.

| Where | Property | Meaning | Count |
|---|---|---|---|
| Run | `--w-spacing-val` | Letter spacing | 1219 |
| Run | `--w-smallCaps` | Small caps | 861 |
| Run | `--w-kern-val` | Kerning threshold | 636 |
| Run | `--w-i-val:false` | Italic switched off | 598 |
| Run | `--w-b-val:false` | Bold switched off | 436 |
| Run | `--w-strike` | Strike-through | |
| Paragraph | `--w-spacing-line`, `--w-spacing-lineRule` | Line spacing, "at least" and "exactly" | |
| Paragraph | `--w-ind-start`, `--w-ind-end`, `--w-ind-hanging` | Indents in their newer spelling | |
| Paragraph | `--w-keepNext`, `--w-widowControl`, `--w-contextualSpacing` | Page flow | |
| Paragraph | `--w-autoSpaceDE`, `--w-autoSpaceDN`, `--w-adjustRightInd`, `--w-bidi`, `--w-suppressAutoHyphens` | Language and spacing switches | |
| Paragraph | shading in less common forms | Background | |
| Table | `--w-trHeight`, `--w-vAlign` | Row height, cell alignment | |
| Table | table width "auto", table indent, table layout | Table geometry | |

## 2. Exact copy: tags still carried as JSON

Nothing is lost here; these are only less readable.

| Tag | Meaning | Count |
|---|---|---|
| `w:rPr` in a paragraph mark | Formatting of the paragraph mark | 8002 |
| `w:numPr` | List membership | 2051 |
| `w:proofErr` | Spelling and grammar marks | 1288 |
| `w:tblStylePr` | Conditional table formatting | 649 |
| `w:lastRenderedPageBreak` | Where Word last broke a page | 524 |
| `w:fldChar` | Complex fields | 250 |
| `w:p` | Paragraphs of the one file with re-declared prefixes | 194 |

Smaller counts: bookmarks, `w:tblGrid`, borders in unusual forms, footnote
separators, header and footer references, VML pictures, drawings, symbols,
equations.

Also not real HTML or CSS yet: theme and numbering definitions, document
defaults, and how tab stops are shown in a browser.

## 3. Plain mode: things HTML cannot ask for yet

| Missing | What it would take |
|---|---|
| Footnotes | An HTML form for a note and its mark, and writing `footnotes.xml` |
| Table of contents | Creating a TOC field from a marker element |
| Page numbers | Creating a PAGE field from a marker element |
| Page orientation and margins | Reading them from the `docx-section` style |
| Header and footer edits | Writing them into the template's header and footer parts |
| Pictures by URL | Fetching them, which needs a decision about network access |
| New named styles | Writing a `<style>` class into `styles.xml` |

## 4. Not verified

- No rebuilt file has been opened in Microsoft Word. In particular, the
  tracked changes and the restarted and lettered lists have been checked only
  as XML and with python-docx.
- Formatting and layout are not covered by any automatic check. Only text is.

## 5. Decisions taken that could be revisited

- Relative font sizes use a 12pt base, not the template's body size.
- Tracked changes from `<del>` and `<ins>` carry the author "Assistant" and no
  date.
- A `<th>` is bold and keeps the alignment of the cell; it is not centred.
- Each `<ol>` starts at 1 unless it has `start`.
