#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回归测试：嵌套表格里的段落必须能被找到并替换。

背景（真实上游 issue：UseJunior/safe-docx#1684）：
    "header and footer paragraphs inside a nested table cannot be edited"
    版式页脚经常用嵌套表格（页码格旁边放图例格），而常见实现只下探一层：
        for tbl in part.tables:          # 只拿顶层表
            for cell in tbl.rows...cells:
                for para in cell.paragraphs:   # 不递归 cell.tables
    于是嵌套表格内的段落完全摸不到。

本测试在正文、页眉、页脚三处各放一个嵌套表格，断言：
  1. 遍历函数能覆盖到嵌套层；
  2. 替换真的生效；
  3. 顶层与嵌套层的替换计数都正确。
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

TMP = HERE / "_nestedtest"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)

TOKEN = "Acme Inc"
REPL = "Globex Ltd"


def add_nested_table(container, depth_marker):
    """在 container（body / header / footer）里放 顶层表 -> 单元格内嵌表。

    页眉页脚的 add_table 需要 width（body 的不需要），这里统一传一个值。
    """
    try:
        outer = container.add_table(rows=1, cols=1)
    except TypeError:
        outer = container.add_table(rows=1, cols=1, width=Inches(6))
    cell = outer.cell(0, 0)
    cell.paragraphs[0].text = f"outer-{depth_marker} {TOKEN}"
    inner = cell.add_table(rows=1, cols=2)
    inner.cell(0, 0).paragraphs[0].text = f"inner-{depth_marker}-a {TOKEN}"
    inner.cell(0, 1).paragraphs[0].text = f"inner-{depth_marker}-b {TOKEN}"
    # 再深一层：inner 的单元格里再套一个表
    deepest = inner.cell(0, 0).add_table(rows=1, cols=1)
    deepest.cell(0, 0).paragraphs[0].text = f"deep-{depth_marker} {TOKEN}"
    return outer


def build(path):
    doc = Document()
    doc.add_paragraph(f"body-plain {TOKEN}")
    add_nested_table(doc, "body")

    hdr = doc.sections[0].header
    hdr.paragraphs[0].text = f"header-plain {TOKEN}"
    add_nested_table(hdr, "header")

    ftr = doc.sections[0].footer
    ftr.paragraphs[0].text = f"footer-plain {TOKEN}"
    add_nested_table(ftr, "footer")

    doc.save(str(path))
    return path


def all_text(doc):
    return "\n".join(p.text for p in docxbatch.docx_paragraphs(doc))


def main():
    fx = build(TMP / "nested.docx")

    doc = Document(str(fx))
    print("=== paragraphs reachable BEFORE fix ===")
    reachable = [p.text for p in docxbatch.docx_paragraphs(doc) if p.text.strip()]
    for t in reachable:
        print(f"  {t}")

    expected = [
        "body-plain", "outer-body", "inner-body-a", "inner-body-b", "deep-body",
        "header-plain", "outer-header", "inner-header-a", "inner-header-b", "deep-header",
        "footer-plain", "outer-footer", "inner-footer-a", "inner-footer-b", "deep-footer",
    ]
    joined = "\n".join(reachable)
    missing = [e for e in expected if e not in joined]
    print(f"\n  reachable: {len(reachable)} paragraph(s)")
    print(f"  missing  : {missing if missing else 'none'}")

    print("\n=== run replace over the whole document ===")
    hits = 0
    for p in docxbatch.docx_paragraphs(doc):
        hits += docxbatch.replace_in_para(p, TOKEN, REPL)
    print(f"  replacements reported: {hits}")
    print(f"  expected              : {len(expected)}")

    doc.save(str(fx))
    doc2 = Document(str(fx))
    after = all_text(doc2)
    leftover = after.count(TOKEN)
    done = after.count(REPL)
    print(f"\n  after replace: {done} replaced, {leftover} token(s) still present")

    print("\n=== verdict ===")
    failures = []
    if missing:
        failures.append(f"unreachable paragraphs: {missing}")
    if leftover:
        failures.append(f"{leftover} occurrence(s) of {TOKEN!r} survived")
    if hits != len(expected):
        failures.append(f"count mismatch: reported {hits}, expected {len(expected)}")

    if failures:
        print("  [FAIL]")
        for f in failures:
            print(f"    - {f}")
    else:
        print("  [OK] every paragraph reachable, every occurrence replaced")

    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
