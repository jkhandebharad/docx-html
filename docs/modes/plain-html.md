# Plain HTML

```bash
python -m docx_html to-html --plain letter.docx letter.html
python -m docx_html to-docx --template letter.docx letter.html new-letter.docx
```

Plain mode gives the body of the document as ordinary HTML and CSS. There is
no JSON, no ids and no Word XML in it, so a person or a model can read it and
write more of it. Everything outside the body comes from a template Word file
when converting back. See [templates.md](templates.md).

## What the HTML looks like

```html
<main class="docx-document">
<div id="section-1" class="docx-section" style="width:612pt;min-height:792pt;padding-top:72pt;...">
<p class="Heading1"><span>Demand for payment</span></p>
<p class="BodyText" style="text-align:justify"><span>Please pay </span><span
   style="font-weight:bold">$4,200</span><span> by 1 May.</span></p>
<p data-list="3-0"><span>First item</span></p>
<table style="width:100%">
  <tr><td style="width:70%"><p><span>Medical</span></p></td>
      <td><p style="text-align:right"><span>$1,000</span></p></td></tr>
</table>
</div>
</main>
```

| In the HTML | Meaning |
|---|---|
| `class="Heading1"` | a style of the template, by its id |
| inline `style` | formatting applied directly to that paragraph, run, table or cell |
| `data-list="3-0"` | list number 3 of the template, level 0 |
| `class="docx-section"` with a width and padding | the page of the template, shown for display; ignored on the way back |
| `<br class="page-break">` | a page break |
| `<img src="data:...">` | an embedded picture |
| `data-object="N"` | text box or shape number N of the template; see [text-boxes-and-shapes.md](text-boxes-and-shapes.md) |

## What plain mode changes on the way out

Plain mode is not an exact copy.

- Tracked changes are accepted.
- Content controls and fields become their text.
- A tab typed inside text becomes a real tab.
- A symbol (`w:sym`) becomes its character in the symbol's font.
- A non-breaking hyphen and a soft hyphen become their characters.
- Unusual border line styles become single, double or dashed.
- Text boxes, shapes, floating pictures and equations are numbered and pointed
  at, not written out.
- Footnote marks are left out and listed in the notes.

## What the way back reads

The way back does not need the exact shape above. It reads ordinary HTML:
headings, `<b>`, lists, tables, `<style>` blocks, old attributes, and the
habits of a model such as a code fence around the answer. The full list is in
[llm/supported-html.md](../llm/supported-html.md).

Anything not understood is reported as a warning. It is never guessed.

## The text check

After every plain conversion the text of the source is compared with the text
of the result, in both directions. If a paragraph did not come through, a note
or warning names it. See [testing/text-check.md](../testing/text-check.md).

The check covers text only. It does not tell you that a font, an indent or a
border came through.

## Converting twice

Converting a document to plain HTML and back, then doing it again, gives the
same text every time. On the sample run, 45 of 65 files gave identical HTML on
the second pass. The other 20 differed in three small ways:

- an empty bold paragraph after a text box loses its bold
- a link gains the `Hyperlink` class
- a picture size changes by 0.0001pt from rounding
