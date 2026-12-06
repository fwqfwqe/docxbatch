# Changelog

## 1.2.0

### Fixed — nested tables are now reachable

`text`, `replace`, `mailmerge` and `normalize` only descended one level into
tables:

```python
for tbl in part.tables:
    for cell in tbl.rows[...].cells:
        for para in cell.paragraphs:      # never looks at cell.tables
```

A paragraph inside a table nested in a cell — inside the body, a header or a
footer — was invisible to every command. Layout footers commonly nest a legend
table beside a page-number cell, so this was not an edge case.

Measured on a fixture with body/header/footer each holding a 3-level nested
table: **6 of 15 paragraphs reachable, 6 of 15 occurrences replaced.**

Traversal is now recursive. Same fixture: 15/15 reachable, 15/15 replaced.

### Fixed — merged cells no longer double-counted

`row.cells` returns one entry per underlying grid column, so a cell merged
across 3 columns appears 3 times — as the *same* `<w:tc>`. Without
de-duplication:

- `text` printed the same paragraph 3 times
- `replace` reported 3× the real hit count
- `mailmerge` filled the same placeholder 3 times

`docx_paragraphs` now de-duplicates by `<w:tc>` element identity. The key has
to be the lxml element, not `id(cell._tc)` — vertically merged cells get a fresh
`_Cell` wrapper per row while sharing one `<w:tc>`, so `id()` drops the whole
column.

Measured: 11 raw walks → 8 unique paragraphs; replace count 6/6 correct.

### Tests

- `test_nested.py` — 3-level nesting in body, header and footer
- `test_merged_cells.py` — horizontal and vertical merges
- `test_ref_loss.py` — comments, footnotes, fields, line breaks survive
- `selftest.py` — end-to-end command run

## 1.1.0

### Fixed — `replace` no longer destroys comments, footnotes, fields or images

The previous implementation joined every run's text, did the replacement, wrote
the result into the first run and blanked the rest:

```python
para.runs[0].text = new
for r in para.runs[1:]:
    r.text = ""
```

`python-docx` implements `run.text = ""` as `clear_content()`, which removes
**every** child of `<w:r>` except `<w:rPr>`. In WordprocessingML these elements
live inside dedicated runs whose `.text` is already `""`:

| Element | What broke |
|---|---|
| `w:commentReference` | comment range markers survived, the comment itself became invisible in Word |
| `w:footnoteReference` | footnote vanished from the page, its body orphaned in `word/footnotes.xml` |
| `w:endnoteReference` | same, for endnotes |
| `w:fldChar` / `w:instrText` | page numbers, TOC entries, cross-references and date fields lost their field codes |
| `w:drawing` / `w:pict` / `w:object` | inline images and embedded objects deleted |
| `w:br` / `w:tab` | line breaks and tabs dropped |

So a document with a footnote anywhere in a replaced paragraph silently lost it.

**The fix**: only runs whose children are exclusively `w:rPr` and `w:t` are
treated as writable. Runs containing anything else are left untouched — they do
not contribute to the joined text and are never blanked. The trade-off: text
that sits between a protected run and a writable run may not be reachable by a
single search phrase, and mixed formatting inside the writable region collapses
to the first writable run's style.

Regression test: `test_ref_loss.py` injects `w:commentReference`,
`w:footnoteReference`, `w:fldChar`, `w:instrText` and `w:br` into paragraphs and
asserts every one survives a replacement.

## 1.0.0

Initial release.

Free: `merge`, `split`, `replace`, `text`, `csv`
Pro: `mailmerge`, `xlsxmerge`, `normalize`
