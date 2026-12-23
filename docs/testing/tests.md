# The tests

```bash
pip install -e ".[dev]"
pytest
```

102 tests, a few seconds. No test needs Microsoft Word or a network. The test
documents are built by the tests themselves with python-docx, so no real
document is stored in the repository.

## Files

| File | Tests | What it covers |
|---|---|---|
| `tests/test_roundtrip.py` | 9 | Exact copy: nothing lost, untouched parts byte-identical, edits in the HTML and in the styles CSS reach the Word file |
| `tests/test_plain.py` | 11 | Plain mode: no document data in the HTML, template parts kept, text boxes and shapes, special characters, borders, the text check, the `check` command |
| `tests/test_llm_edits.py` | 82 | The 78 scenarios plus four focused tests: lists without list definitions in the template, model remarks, `<style>` rules, tracked changes |
| `tests/conftest.py` | | The shared test documents |

## Test documents

| Fixture | What it is |
|---|---|
| `rich_docx` | A document with headings, direct formatting, tab stops, lists, a table, a picture, a header and footer, and a second, landscape section |
| `textutil_docx` | A document written by another generator (macOS `textutil`); skipped where that tool is missing |
| `shapes_docx` | `rich_docx` with a text box, a line shape, a symbol, a typed tab, borders and cell padding added |
| `template` | One heading and one paragraph: the smallest template a firm might upload |

## The gap list

`GAPS` in `tests/test_llm_edits.py` names every scenario that does not work
and says whether it warns. The test for a listed scenario asserts that it
still fails, and that a warning is present exactly when the list says so. When
a gap is fixed, the test fails until the name is removed. The list cannot go
stale.

## Checking real documents

The tests use made-up documents. To try real ones, use the `check` command on
a folder; see [text-check.md](text-check.md). Keep client documents out of the
repository.
