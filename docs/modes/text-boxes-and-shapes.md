# Text boxes, shapes, floating pictures and equations

These have no plain HTML form. Plain mode numbers them in the order they occur
in the document, and the HTML only points at them.

```html
<div class="docx-textbox" data-object="1"><p>Index No. 123</p></div>
<span class="docx-object" data-object="2"></span>
```

| Kind | In the HTML | Editable |
|---|---|---|
| Text box | `<div class="docx-textbox" data-object="N">` with its paragraphs inside | The text inside |
| Line, rectangle or other shape | `<span class="docx-object" data-object="N">` | No |
| Floating picture | `<img class="docx-object" data-object="N">` | No |
| Equation | `<span class="docx-object" data-object="N">` showing the equation's text | No |

A browser shows each one with a dashed outline so it is easy to see.

## Going back

Object N is copied from the template and placed where the HTML points at it.

- The text inside a `docx-textbox` replaces the text of that box. The box
  keeps its position, size and border.
- A `docx-object` is placed as it is in the template.
- A pointer may be moved to another place in the HTML. The object moves with
  it.
- If a pointer is deleted from the HTML, the object is not in the new
  document.
- If the template has no object with that number, the text is kept as ordinary
  paragraphs and a warning says so.

The numbers refer to the template. Use the document itself as the template
when a model edits it, or the numbers will not match.

## Why this matters

Captions of court papers are often drawn as text boxes. Before this was
handled, plain mode dropped them: the index number and court name of six
sample documents were missing from the HTML. See
[testing/sample-run.md](../testing/sample-run.md).
