#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 docxbatch 版本号从 1.0.0 提到 1.1.0（修引用丢失缺陷）。"""
import io
import pathlib
import re
import sys

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

ROOT = pathlib.Path(__file__).resolve().parent
EDITS = [
    ("docxbatch.py", 'VERSION = "1.0.0"', 'VERSION = "1.1.0"'),
    ("pyproject.toml", 'version = "1.0.0"', 'version = "1.1.0"'),
]

for fname, old, new in EDITS:
    p = ROOT / fname
    t = p.read_text(encoding="utf-8")
    if new in t:
        print(f"{fname}: already bumped")
        continue
    if old not in t:
        sys.exit(f"[!] {fname}: pattern {old!r} not found")
    p.write_text(t.replace(old, new, 1), encoding="utf-8", newline="")
    print(f"{fname}: {old} -> {new}")

sys.path.insert(0, str(ROOT))
import docxbatch  # noqa: E402
print(f"runtime VERSION = {docxbatch.VERSION}")
assert docxbatch.VERSION == "1.1.0"
print("[OK] version bumped")
