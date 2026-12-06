#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docxbatch 自测：真实生成样例文件，跑通全部命令。"""
import io
import shutil
import subprocess
import sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from docx import Document          # noqa: E402
from openpyxl import Workbook      # noqa: E402

TMP = HERE / "_selftest"
if TMP.exists():
    shutil.rmtree(TMP)
TMP.mkdir(parents=True)


def sh(*args):
    r = subprocess.run([sys.executable, str(HERE / "docxbatch.py"), *map(str, args)],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "").strip()
    err = (r.stderr or "").strip()
    print(f"$ docxbatch {' '.join(map(str,args))}\n{out}{err}")
    return r


# --- 样例数据 ---
a = Document(); a.add_heading("第一章 合同", 1); a.add_paragraph("甲方：示例公司A")
a.add_paragraph("乙方：示例公司B"); a.save(TMP / "a.docx")
b = Document(); b.add_heading("第二章 附件", 1); b.add_paragraph("甲方：示例公司A")
b.add_paragraph("补充条款"); b.save(TMP / "b.docx")

wb = Workbook(); ws = wb.active; ws.title = "客户"
ws.append(["姓名", "公司", "金额"])
ws.append(["张三", "甲公司", 12000])
ws.append(["李四", "乙公司", 8800])
wb.save(TMP / "data.xlsx")

tpl = Document(); tpl.add_heading("合作确认函", 1)
tpl.add_paragraph("尊敬的 {{姓名}}：")
tpl.add_paragraph("您所在的 {{公司}} 本期金额为 {{金额}} 元。")
tpl.save(TMP / "tpl.docx")

print("=== 1 merge ===");   assert sh("merge", TMP / "a.docx", TMP / "b.docx", "-o", TMP / "all.docx").returncode == 0
print("=== 2 split ===");   assert sh("split", TMP / "all.docx", "-o", TMP / "sp").returncode == 0
print("=== 3 replace ==="); assert sh("replace", TMP / "a.docx", "--find", "甲方", "--to", "委托方", "-o", TMP / "rep").returncode == 0
print("=== 4 text ===");    assert sh("text", TMP / "a.docx").returncode == 0
print("=== 5 csv ===");     assert sh("csv", TMP / "data.xlsx", "-o", TMP / "csvs").returncode == 0

print("=== 6 pro gate (expect exit 2) ===")
r = sh("mailmerge", TMP / "tpl.docx", TMP / "data.xlsx", "-o", TMP / "mm")
assert r.returncode == 2, "Pro 门禁未生效"

print("=== 7 产物校验 ===")
checks = [
    (TMP / "all.docx").exists(),
    any((TMP / "sp").glob("*.docx")),
    (TMP / "rep" / "a.docx").exists(),
    any((TMP / "csvs").glob("*.csv")),
]
print("产物存在:", checks)
assert all(checks), "产物缺失"

from docx import Document as D
txt = "\n".join(p.text for p in D(str(TMP / "rep" / "a.docx")).paragraphs)
assert "委托方" in txt, "替换未生效"
print("[OK] 替换已生效:", txt.replace("\n", " | "))
print("[OK] 全部自测通过")
