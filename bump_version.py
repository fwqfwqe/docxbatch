#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 docxbatch 版本号提到 1.2.0（修嵌套表格遍历 + 合并单元格去重）。"""
import io
import pathlib
import sys

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

ROOT = pathlib.Path(__file__).resolve().parent
OLD, NEW = "1.1.0", "1.2.0"

for fname in ("docxbatch.py", "pyproject.toml"):
    p = ROOT / fname
    t = p.read_text(encoding="utf-8")
    if f'"{NEW}"' in t or f"version = \"{NEW}\"" in t:
        print(f"{fname}: already at {NEW}")
        continue
    if OLD not in t:
        sys.exit(f"[!] {fname}: version {OLD} not found")
    p.write_text(t.replace(OLD, NEW, 1), encoding="utf-8", newline="")
    print(f"{fname}: {OLD} -> {NEW}")

sys.path.insert(0, str(ROOT))
import docxbatch  # noqa: E402
print(f"runtime VERSION = {docxbatch.VERSION}")
assert docxbatch.VERSION == NEW
print("[OK] version bumped")
