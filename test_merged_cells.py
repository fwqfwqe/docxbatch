#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回归测试：合并单元格不得被重复计数。

row.cells 按底层网格列返回单元格，一个横向合并 3 列的单元格会在 row.cells
里出现 3 次（同一个 <w:tc> 对象）。不去重的话：
  - text 命令会把同一段输出 3 遍
  - replace 会把命中数报成 3 倍
  - mailmerge 会重复填充
"""
import io
import shutil
import sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from docx import Document            # noqa: E402
import docxbatch                     # noqa: E402

TMP = HERE / "_mergetest"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)

TOKEN = "Acme Inc"
REPL = "Globex Ltd"


def build(path):
    doc = Document()
    doc.add_paragraph("before table")

    tbl = doc.add_table(rows=3, cols=3)
    # 第 0 行：三格合并成一格
    merged = tbl.cell(0, 0).merge(tbl.cell(0, 2))
    merged.paragraphs[0].text = f"merged-header {TOKEN}"
    # 第 1 行：正常三格
    for j, v in enumerate([f"a {TOKEN}", f"b {TOKEN}", f"c {TOKEN}"]):
        tbl.cell(1, j).paragraphs[0].text = v
    # 第 2 行：纵向合并前两格
    vmerged = tbl.cell(2, 0).merge(tbl.cell(2, 1))
    vmerged.paragraphs[0].text = f"vmerged {TOKEN}"
    tbl.cell(2, 2).paragraphs[0].text = f"last {TOKEN}"

    doc.add_paragraph("after table")
    doc.save(str(path))
    return path


def main():
    fx = build(TMP / "merge.docx")
    doc = Document(str(fx))

    raw = [p.text for p in docxbatch._iter_container(doc) if p.text.strip()]
    raw += [p.text for p in docxbatch._iter_container(doc.sections[0].header)
            if p.text.strip()]
    dedup = [p.text for p in docxbatch.docx_paragraphs_dedup(doc) if p.text.strip()]
    default = [p.text for p in docxbatch.docx_paragraphs(doc) if p.text.strip()]

    print("=== raw container walk (no dedup) ===")
    for t in raw:
        print(f"  {t}")
    print(f"  count = {len(raw)}")

    print("\n=== docx_paragraphs_dedup ===")
    for t in dedup:
        print(f"  {t}")
    print(f"  count = {len(dedup)}")

    print("\n=== docx_paragraphs (default) ===")
    print(f"  count = {len(default)}")
    print(f"  identical to dedup: {default == dedup}")

    print("\n=== replace count check ===")
    hits_raw = sum(docxbatch.replace_in_para(p, TOKEN, REPL)
                   for p in docxbatch._iter_container(doc))
    doc2 = Document(str(fx))
    hits_dedup = sum(docxbatch.replace_in_para(p, TOKEN, REPL)
                     for p in docxbatch.docx_paragraphs_dedup(doc2))
    print(f"  raw walk reported : {hits_raw}")
    print(f"  dedup reported    : {hits_dedup}")
    print(f"  true occurrences  : 6  (merged-header 1 + row1 3 + vmerged 1 + last 1)")

    failures = []
    if hits_dedup != 6:
        failures.append(f"dedup count {hits_dedup} != 6")
    if default != dedup:
        failures.append("docx_paragraphs default is not the dedup version")
    if hits_raw != hits_dedup:
        print(f"  note: raw walk over-reports by {hits_raw - hits_dedup} "
              f"(merged cells visited multiple times)")

    print("\n=== verdict ===")
    if failures:
        print("  [FAIL]")
        for f in failures:
            print(f"    - {f}")
    else:
        print("  [OK] merged cells counted once, 6/6 occurrences replaced")

    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
