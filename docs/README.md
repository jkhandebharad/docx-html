# docx-html documentation

docx-html converts Word files to HTML and back. It has two modes:

- **Exact copy:** the HTML holds the whole Word file, and converting back gives
  the same file. Nothing is lost.
- **Plain HTML:** the HTML holds only the body as ordinary HTML and CSS, so a
  person or a model can read and write it. Converting back needs a template
  Word file, which supplies the header, footer, page setup and styles.

## Where to start

| You want to | Read |
|---|---|
| Install it and run a conversion | [getting-started/install-and-commands.md](getting-started/install-and-commands.md) |
| Use the upload page instead of a terminal | [getting-started/web-page.md](getting-started/web-page.md) |
| Understand the exact-copy mode | [modes/exact-copy.md](modes/exact-copy.md) |
| Understand the plain HTML mode | [modes/plain-html.md](modes/plain-html.md) |
| Know what the template supplies and how to choose one | [modes/templates.md](modes/templates.md) |
| Handle text boxes, shapes and equations | [modes/text-boxes-and-shapes.md](modes/text-boxes-and-shapes.md) |
| Have a model write or edit documents | [llm/prompt-rules.md](llm/prompt-rules.md) |
| See which HTML the converter understands | [llm/supported-html.md](llm/supported-html.md) |
| See the 78 lawyer-style requests and their results | [llm/scenarios.md](llm/scenarios.md) |
| Know what does not work | [llm/known-gaps.md](llm/known-gaps.md) |
| Check a batch of new Word files | [testing/text-check.md](testing/text-check.md) |
| See what the run on 65 real documents found | [testing/sample-run.md](testing/sample-run.md) |
| Run or extend the tests | [testing/tests.md](testing/tests.md) |
| Find your way around the code | [internals/code-map.md](internals/code-map.md) |
| See the work that is still open | [internals/open-work.md](internals/open-work.md) |

## Folders

```
docs/
  getting-started/   install, commands, the web page
  modes/             the two modes, templates, text boxes and shapes
  llm/               documents written by a model: rules, supported HTML, scenarios, gaps
  testing/           the text check, the sample run, the test suite
  internals/         code map and open work
```
