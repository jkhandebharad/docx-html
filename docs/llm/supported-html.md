# HTML the converter understands

This is what `to-docx --template` reads. Anything not listed is either ignored
with a warning or treated as plain text.

## Structure

| HTML | In Word |
|---|---|
| `<p>`, `<div>` with text | Paragraph |
| `<h1>` to `<h6>` | Paragraph with the template's heading style |
| `<br>` | Line break |
| `<br class="page-break">` | Page break |
| `<hr>` | Empty paragraph with a line under it |
| `<pre>` | Paragraphs that keep their line breaks and spaces |
| `<blockquote>` | Paragraph indented 0.5in on both sides |
| `<center>` | Centred paragraph |
| `<a href>` | Link (web and `mailto:`) |
| `<img src="data:...">` | Embedded picture |
| `<header>`, `<footer>` | Ignored, with a warning |
| `<script>`, comments, `onclick` | Ignored |
| A full page with `<html>`, `<head>`, `<title>` | Only the body is used |

Unclosed tags, a `<div>` inside a `<p>`, and an answer cut off mid-tag are
repaired the way a browser would.

## Text

| HTML or CSS | In Word |
|---|---|
| `<b>`, `<strong>`, `font-weight:bold` | Bold |
| `<i>`, `<em>`, `font-style:italic` | Italic |
| `<u>`, `text-decoration:underline` | Underline |
| `<s>`, `<strike>`, `text-decoration:line-through` | Strike-through |
| `<del>`, `<ins>` | Tracked deletion and insertion, author "Assistant" |
| `<sup>`, `<sub>` | Superscript, subscript |
| `<mark>`, `background-color` on a span | Highlight or shading |
| `<code>`, `<tt>`, `<kbd>`, `<samp>` | Fixed-width font |
| `<font color face>` | Colour and font |
| `color` | Text colour: hex, `rgb()`, `rgba()`, colour names |
| `font-family` | The first font in the list |
| `font-size` | pt, px, in, cm, mm; `em`, `rem` and `%` against 12pt |
| `font-variant:small-caps` | Small caps |
| `text-transform:uppercase` | All caps |
| `<input type="checkbox">` | ☑ or ☐ |
| `<input type="text" value>` | The value as text |

## Paragraphs

| CSS or attribute | In Word |
|---|---|
| `text-align`, `align=` | Left, right, centre, justified |
| `margin-left`, `margin-right` | Indents |
| `text-indent` | First-line indent; negative with a left margin gives a hanging indent |
| `margin-top`, `margin-bottom` | Space before and after |
| `line-height:2` | Double spacing |
| `line-height:24pt` | Exact line spacing |
| `border-*` | Paragraph borders; `padding-*` is the space to the text |
| `background-color` | Paragraph shading |
| `page-break-before:always`, `break-before:page` | Page break before |
| `page-break-after:always`, `break-after:page` | Page break after, also on an empty `<div>` |
| `page-break-after:avoid` | Keep with next |
| `page-break-inside:avoid` | Keep lines together |

## Lists

| HTML | In Word |
|---|---|
| `<ul>` | Bulleted list |
| `<ol>` | Numbered list; every `<ol>` starts again at 1 |
| `<ol start="5">` | Starts at 5 |
| `<ol type="a">`, `A`, `i`, `I`, or `list-style-type` | Letters or roman numbers |
| A list inside an `<li>` | The next level |
| `data-list="3-0"` on a paragraph | List 3 of the template, level 0 |

If the template has no list definitions, they are created.

## Tables

| HTML or CSS | In Word |
|---|---|
| `<table>`, `<tr>`, `<td>` | Table, row, cell |
| `<th>` | Cell with bold text |
| `<thead>` | Header row that repeats on each page |
| `<caption>` | A paragraph above the table |
| `colspan`, `rowspan` | Merged cells |
| `border="1"` | Borders on every cell |
| `border`, `border-*` on table or cell | Borders; `border:none` removes them |
| `width` on a table or cell | Percent or a length |
| `text-align`, `color`, `font-*` on a cell | Applied to the paragraphs inside |
| `vertical-align`, `valign=` | Cell alignment top, middle, bottom |
| `background-color`, `bgcolor=` | Cell shading |
| `padding-*` on a cell | Cell padding |
| `height` on a row | Row height |
| A table inside a cell | Nested table |

## Style blocks

A `<style>` block in the HTML is applied before conversion. Supported
selectors: a tag (`td`), a class (`.num`), an id (`#total`), a tag with
classes (`td.num`), and descendants (`.report td.num`). The more specific rule
wins, as in a browser, and inline `style` wins over both.

`@media`, `@page` and other `@` rules are skipped. So are pseudo-classes such
as `:first-child`.

Styles on `<body>`, a `<div>` or a `<section>` that a browser passes down
(font, colour, alignment, line height) reach the paragraphs inside.

## Model habits

| In the answer | What happens |
|---|---|
| A code fence around the HTML | Removed, with a warning |
| A sentence before or after the HTML | Removed, with a warning |
| HTML entities (`&sect;`, `&mdash;`) | Become their characters |
| Raw Word data (`--w-...` JSON, `data-x`) | Ignored; plain mode never reads it |

## Warned and ignored

`float`, `position`, `letter-spacing`, side-by-side layout (`display:flex`,
`display:grid`, `columns`), a class the template does not have, a picture by URL, and `<header>` or `<footer>`. Each gives a
warning that names it.
