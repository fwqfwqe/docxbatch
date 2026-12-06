# Changelog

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
