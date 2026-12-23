# The text check

Word files can hold things this project has not met yet. When that happens the
risk is that text disappears and nobody notices. The text check is there to
make that impossible to miss.

## What it does

After every plain conversion, the text of the source is compared with the text
of the result.

| Direction | Compared | Reported as |
|---|---|---|
| Word → plain HTML | Paragraphs of the Word file against paragraphs of the HTML | a note |
| Plain HTML → Word | Blocks of text in the HTML against the new Word file | a warning |

A message gives the start of the first affected paragraph, so it can be found.

The code that reads the text (`docx_html/check.py`) shares nothing with the
code that converts. A mistake in the converter cannot hide itself by being
repeated in the check.

## What counts as the same

- Spaces and line ends are ignored.
- A tab and a line break count as text, so a lost tab is reported.
- Text the conversion drops on purpose is left out of the comparison: deleted
  text of a tracked change, and the header and footer.
- On the way back, each block of text in the HTML must be found, in order, in
  the new document.

## What it does not cover

Only text. A lost font, indent, border or picture is not reported by this
check. Unknown formatting is reported separately, as a warning that names the
CSS property or class.

## Checking a batch

Before relying on the converter for a new kind of document, run a batch
through it:

```bash
python -m docx_html check path/to/folder
```

Each file goes through these steps:

1. Exact copy there and back; every part is compared.
2. Plain HTML out; notes are collected.
3. Plain HTML back, with the file as its own template; warnings are collected.
4. The text of the rebuilt file is compared with the original.
5. Every XML part of the rebuilt file is parsed.

The output is one line per file:

```
ok       letters/demand.docx
PROBLEM  pleadings/complaint.docx
    plain HTML: <what did not come through, with the start of the paragraph>
65 file(s) checked, 1 with problems
```

The command exits with 1 if any file has a problem, so it can run in a build.

## When a file shows a problem

1. Look at the message. It names the direction and the first paragraph.
2. Find that paragraph in Word and see what is unusual about it: a text box, a
   field, a content control, a shape.
3. Add a small file with the same construct to the tests, then handle it in
   `docx_html/plain.py`.

The six kinds of problem found so far are described in
[sample-run.md](sample-run.md).
