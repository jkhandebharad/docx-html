# The 78 scenarios

`tests/test_llm_edits.py` holds 78 requests a lawyer or an assistant might
make, each written as the HTML a model would produce for it. Every one is
converted with a template that has only a heading and one paragraph, and the
resulting Word file is checked.

| Result | Count | Meaning |
|---|---|---|
| Works | 70 | The Word file has what was asked for |
| Warned | 5 | It does not work, and a warning says so |
| Silent | 3 | It does not work, and nothing says so |

"Works" means the expected Word XML is present and the file opens with
python-docx. None of the results has been viewed in Microsoft Word.

The cases that do not work are explained in [known-gaps.md](known-gaps.md).

## Tables and reports (17)

| Request | Result |
|---|---|
| Damages table with amounts right-aligned in the cell | Works |
| Right alignment on a `<p>` inside a cell | Works |
| Bold total row with `<th>` | Works |
| Merged cells with `colspan` | Works |
| Merged cells with `rowspan` | Works |
| Table borders with `border="1"` | Works |
| Table borders from a `<style>` rule on `td` | Works |
| Table width 100% | Works |
| Column widths in percent | Works |
| Column widths in inches | Works |
| Coloured status cell for a report | Works |
| Cell content aligned to the middle | Works |
| A table inside a table | Works |
| Table caption | Works |
| Header row that repeats on each page (`<thead>`) | Works |
| Signature block: two cells, no borders | Works |
| Signature line as a bottom border | Works |

## Text formatting (16)

| Request | Result |
|---|---|
| Underline, bold and italic together | Works |
| Yellow highlight on a span | Works |
| `<mark>` highlight | Works |
| Strike-through with `<s>` | Works |
| Strike-through with CSS `line-through` | Works |
| Redline with `<del>` and `<ins>` | Works, as tracked changes |
| Small caps | Works |
| All caps with `text-transform` | Works |
| A font list with fallbacks | Works; the first font is used |
| Font size in `em` | Works, against 12pt |
| Font size in `px` | Works |
| Colour by name (`darkblue`) | Works |
| Colour as `rgba()` | Works |
| The old `<font color>` tag | Works |
| Superscript ordinal (1st) | Works |
| Styling that exists only in a `<style>` class | Works |

## Paragraph layout (16)

| Request | Result |
|---|---|
| Double spacing (`line-height:2`) | Works |
| Line height in points | Works, as exact spacing |
| First-line indent of 0.5in | Works |
| Hanging indent | Works |
| Block quote | Works |
| Justified text | Works |
| Centred with `<center>` | Works |
| The old `align` attribute | Works |
| Page break before an exhibit (CSS) | Works |
| Page break with `<br class="page-break">` | Works |
| Page break with `break-after` on an empty `<div>` | Works |
| Keep a heading with the next paragraph | Works |
| Horizontal rule `<hr>` | Works |
| Blank lines with `<br><br>` | Works |
| Spacing with several non-breaking spaces | Works |
| `<pre>` keeps its line breaks | Works |

## Lists and numbering (6)

| Request | Result |
|---|---|
| Numbered list | Works |
| Nested list | Works |
| Two separate numbered lists, each starting at 1 | Works |
| A list that starts at 5 | Works |
| A lettered list (`type="a"`) | Works |
| Numbers typed as text ("1. First") | Works; they stay text |

## References, pictures and fields (7)

| Request | Result |
|---|---|
| Web link | Works |
| `mailto:` link | Works |
| Embedded picture | Works |
| Picture by URL | Warned |
| Footnote written as a superscript and a note paragraph | Silent |
| "Page X of Y" | Warned |
| Table of contents | Silent |

## Model habits (16)

| Request | Result |
|---|---|
| A code fence around the HTML | Works; removed with a warning |
| A sentence before the HTML | Works; removed with a warning |
| A full page with `<head>` and `<title>` | Works; the title is not printed |
| An HTML comment | Works; not printed |
| Entities such as `&sect;` and `&mdash;` | Works |
| Unclosed tags | Works |
| A `<div>` inside a `<p>` | Works |
| An answer cut off in the middle of a tag | Works; the complete part is kept |
| `<script>` and `onclick` | Works; ignored |
| Raw Word data slipped into the HTML | Works; ignored |
| Checkbox characters (☐ ☑) | Works |
| Form inputs (checkbox, text field) | Works; become characters and text |
| Header and footer written in the HTML | Warned |
| Landscape page for a wide table | Silent |
| Two columns with `display:flex` | Warned |
| Date pushed right with `float:right` | Warned |

## Adding a scenario

Add one `case(...)` line to `tests/test_llm_edits.py`: a name, the HTML, and
one or more checks on the Word XML. If it does not work yet, add the name to
`GAPS` as `'warned'` or `'silent'`. The test fails when a gap is closed and
still listed, so the list stays true.
