#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回归测试：find/replace 不得摧毁批注引用、脚注引用、域代码与图片。

背景（真实上游 issue：wjgoarxiv/publisher-docx-skill#1）：
    python-docx 的 `run.text = ""` 会调用 clear_content()，
    它移除该 <w:r> 下除 <w:rPr> 外的**所有**子元素。
    而 <w:commentReference> / <w:footnoteReference> / <w:fldChar> / <w:drawing>
    都挂在 <w:r> 里，且这些 run 的 .text 本来就是 ""。
    于是「合并 run 文本再写回第一个 run」这个常见写法会静默吃掉这些引用：

      - 脚注从页面上消失，正文留在 word/footnotes.xml 里变成孤儿
      - 批注的 commentRangeStart/End 还在，但 commentReference 没了，批注在 Word 里不可见

本测试直接注入这些元素，验证替换后它们仍然存在。
"""
import io
import shutil
import sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from docx import Document                      # noqa: E402
from docx.oxml import OxmlElement              # noqa: E402
from docx.oxml.ns import qn                    # noqa: E402

import docxbatch                               # noqa: E402

TMP = HERE / "_reftest"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)

# 这些元素一旦被 run.text = "" 清掉，文档就永久丢内容
PROTECTED_TAGS = ("commentReference", "footnoteReference", "endnoteReference",
                  "drawing", "pict", "object", "br", "tab", "fldChar",
                  "instrText", "sym", "cr", "noBreakHyphen", "softHyphen")


def count_protected(para):
    """统计段落里受保护元素的数量（按标签名）。"""
    found = {}
    for r in para._p.findall(qn("w:r")):
        for child in r.iterchildren():
            tag = child.tag.split("}")[-1]
            if tag in PROTECTED_TAGS:
                found[tag] = found.get(tag, 0) + 1
    return found


def add_run_with(para, tag, **attrs):
    """往段落追加一个只含指定元素的 run（模拟 Word 的真实结构）。"""
    r = OxmlElement("w:r")
    el = OxmlElement(f"w:{tag}")
    for k, v in attrs.items():
        el.set(qn(f"w:{k}"), str(v))
    r.append(el)
    para._p.append(r)
    return r


def build_fixture(path):
    doc = Document()

    # 段落 1：文字被拆成两个 run，中间夹一个批注引用
    p1 = doc.add_paragraph()
    p1.add_run("Contractor: ")
    p1.add_run("Acme ")
    add_run_with(p1, "commentReference", id="1")
    p1.add_run("Inc")
    p1.add_run(" agrees.")

    # 段落 2：文字 + 脚注引用
    p2 = doc.add_paragraph()
    p2.add_run("See clause 4")
    add_run_with(p2, "footnoteReference", id="2")
    p2.add_run(" for Acme Inc details.")

    # 段落 3：文字 + 域代码（页码/TOC 就是这么存的）
    p3 = doc.add_paragraph()
    p3.add_run("Page ")
    add_run_with(p3, "fldChar", fldCharType="begin")
    add_run_with(p3, "instrText")
    p3.add_run(" of Acme Inc")
    add_run_with(p3, "fldChar", fldCharType="end")

    # 段落 4：文字 + 换行符
    p4 = doc.add_paragraph()
    p4.add_run("Line one Acme Inc")
    add_run_with(p4, "br")
    p4.add_run("Line two")

    # 段落 5：纯文字，作为「必须真的替换成功」的对照组
    p5 = doc.add_paragraph()
    p5.add_run("Plain Acme Inc text, no references.")

    doc.save(str(path))
    return path


def main():
    fx = build_fixture(TMP / "ref.docx")
    doc = Document(str(fx))
    paras = doc.paragraphs

    before = [count_protected(p) for p in paras]
    print("=== protected elements BEFORE replace ===")
    for i, c in enumerate(before, 1):
        print(f"  para{i}: {c or '{}'}")

    print("\n=== run docxbatch replace ===")
    hits = 0
    for p in paras:
        hits += docxbatch.replace_in_para(p, "Acme Inc", "Globex Ltd")
    print(f"  replacements reported: {hits}")

    after = [count_protected(p) for p in paras]
    print("\n=== protected elements AFTER replace ===")
    for i, c in enumerate(after, 1):
        print(f"  para{i}: {c or '{}'}")

    print("\n=== verdict ===")
    failures = []
    for i, (b, a) in enumerate(zip(before, after), 1):
        for tag, n in b.items():
            got = a.get(tag, 0)
            if got < n:
                failures.append(f"para{i}: {tag} {n} -> {got}  LOST")
    if failures:
        print("  [FAIL] reference loss detected:")
        for f in failures:
            print(f"    - {f}")
    else:
        print("  [OK] every protected element survived")

    # 替换本身必须真的生效
    text = "\n".join(p.text for p in paras)
    replaced_ok = "Globex Ltd" in text
    print(f"  [{'OK' if replaced_ok else 'FAIL'}] replacement applied: {replaced_ok}")
    if not replaced_ok:
        failures.append("replacement did not apply")

    shutil.rmtree(TMP, ignore_errors=True)
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
