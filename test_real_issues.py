#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""对照测试：docxbatch 1.2.0 能否覆盖三个真实 issue 描述的丢内容场景。

目标 issue（都是真实在等的 open issue）：
  1. QwenLM/Qwen-Agent#1112  Word parser silently drops nested table content
  2. ai-pipestream/grPOIc#18   Emit nested DOCX tables instead of dropping their content
  3. PaddlePaddle/PaddleOCR#18435  doc2md drops nested tables from DOCX cells

统一症状：解析器只走顶层表格，嵌套表内容整段丢失。
本脚本构造这些场景，验证 1.2.0 的递归遍历 + 去重是否真的不丢。
"""
import io
import shutil
import sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from docx import Document            # noqa: E402
from docx.shared import Inches       # noqa: E402
import docxbatch                     # noqa: E402

TMP = HERE / "_drop"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)


def naive_text(doc):
    """常见实现：只走顶层表格 —— 这就是那些 issue 里的解析器行为。"""
    out = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                out += [p.text for p in cell.paragraphs]
    return [t for t in out if t.strip()]


def build_lesson(path):
    """Qwen-Agent#1112 场景：教案文档，表格里嵌知识点表。"""
    doc = Document()
    doc.add_heading("Lesson 3", 1)
    doc.add_paragraph("Objectives below.")

    outer = doc.add_table(rows=2, cols=2)
    outer.cell(0, 0).paragraphs[0].text = "Topic"
    outer.cell(0, 1).paragraphs[0].text = "Detail"
    outer.cell(1, 0).paragraphs[0].text = "Fractions"
    cell = outer.cell(1, 1)
    cell.paragraphs[0].text = "See breakdown:"
    inner = cell.add_table(rows=2, cols=2)
    inner.cell(0, 0).paragraphs[0].text = "numerator"
    inner.cell(0, 1).paragraphs[0].text = "top number"
    inner.cell(1, 0).paragraphs[0].text = "denominator"
    inner.cell(1, 1).paragraphs[0].text = "bottom number"
    doc.save(str(path))


def build_grpoic(path):
    """grPOIc#18 场景：需要在输出里保留嵌套表内容。"""
    doc = Document()
    doc.add_paragraph("Report header")
    outer = doc.add_table(rows=1, cols=2)
    outer.cell(0, 0).paragraphs[0].text = "Section A"
    cell = outer.cell(0, 1)
    cell.paragraphs[0].text = "metrics:"
    inner = cell.add_table(rows=2, cols=1)
    inner.cell(0, 0).paragraphs[0].text = "latency 12ms"
    inner.cell(1, 0).paragraphs[0].text = "throughput 900/s"
    doc.save(str(path))


def build_doc2md(path):
    """PaddleOCR#18435 场景：doc2md 转换时丢掉单元格内的嵌套表。"""
    doc = Document()
    doc.add_heading("Spec", 1)
    outer = doc.add_table(rows=1, cols=1)
    cell = outer.cell(0, 0)
    cell.paragraphs[0].text = "Parameters"
    inner = cell.add_table(rows=3, cols=2)
    for i, (k, v) in enumerate([("timeout", "30s"), ("retries", "3"), ("backoff", "2x")]):
        inner.cell(i, 0).paragraphs[0].text = k
        inner.cell(i, 1).paragraphs[0].text = v
    doc.save(str(path))


def build_header_footer(path):
    """版式页脚：页码格 + 图例格（合并单元格）。safe-docx#1684 的 t39 形状。"""
    doc = Document()
    doc.add_paragraph("body")
    ftr = doc.sections[0].footer
    ftr.paragraphs[0].text = "footer line"
    try:
        outer = ftr.add_table(rows=1, cols=2)
    except TypeError:
        outer = ftr.add_table(rows=1, cols=2, width=Inches(6))
    outer.cell(0, 0).paragraphs[0].text = "Page 1"
    merged = outer.cell(0, 1).merge(outer.cell(0, 1))
    merged.paragraphs[0].text = "Legend"
    inner = merged.add_table(rows=1, cols=1)
    inner.cell(0, 0).paragraphs[0].text = "legend detail"
    doc.save(str(path))


CASES = [
    ("Qwen-Agent#1112 lesson", build_lesson, ["numerator", "denominator"]),
    ("grPOIc#18 metrics", build_grpoic, ["latency 12ms", "throughput 900/s"]),
    ("PaddleOCR#18435 doc2md", build_doc2md, ["timeout", "retries", "backoff"]),
    ("safe-docx#1684 t39 footer", build_header_footer, ["Page 1", "Legend", "legend detail"]),
]


def main():
    print(f"docxbatch VERSION = {docxbatch.VERSION}\n")
    results = []
    for name, builder, must_find in CASES:
        p = TMP / (name.split("#")[0].replace("/", "_") + ".docx")
        builder(p)
        doc = Document(str(p))

        naive = "\n".join(naive_text(doc))
        ours = "\n".join(x.text for x in docxbatch.docx_paragraphs(doc))

        naive_miss = [k for k in must_find if k not in naive]
        ours_miss = [k for k in must_find if k not in ours]

        print(f"=== {name} ===")
        print(f"  naive parser  : found {len(must_find) - len(naive_miss)}/{len(must_find)}"
              f"  missing={naive_miss}")
        print(f"  docxbatch 1.2 : found {len(must_find) - len(ours_miss)}/{len(must_find)}"
              f"  missing={ours_miss if ours_miss else 'none'}")
        ok = not ours_miss
        print(f"  [{'OK' if ok else 'FAIL'}]")
        results.append((name, ok, naive_miss, ours_miss))
        print()

    print("=== summary ===")
    for name, ok, nm, om in results:
        print(f"  {'OK  ' if ok else 'FAIL'}  {name}")
        if nm:
            print(f"         naive parser drops: {nm}")
        if om:
            print(f"         docxbatch drops   : {om}")

    all_ok = all(r[1] for r in results)
    print(f"\n[{'OK' if all_ok else 'FAIL'}] all {len(results)} real-issue scenarios covered")
    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
