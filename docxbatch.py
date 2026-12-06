#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docxbatch — 批量处理 Word / Excel 的命令行工具（零依赖：python-docx + openpyxl）

免费命令：merge / split / replace / text / csv
Pro 命令：mailmerge / xlsxmerge / normalize   （需 --activate 激活）

用法示例：
    python docxbatch.py merge  a.docx b.docx -o all.docx
    python docxbatch.py split  big.docx --by heading1 -o outdir
    python docxbatch.py replace ./docs --find "甲方" --to "乙方"
    python docxbatch.py text    a.docx
    python docxbatch.py csv     book.xlsx -o outdir
    python docxbatch.py mailmerge tpl.docx data.xlsx -o outdir        # Pro
    python docxbatch.py xlsxmerge ./books -o all.xlsx                 # Pro
    python docxbatch.py normalize ./docs --font "宋体" --size 12       # Pro
    python docxbatch.py --activate 0x<交易哈希>                       # 链上付款后激活
"""
import argparse
import csv
import json
import os
import re
import sys
import time
import urllib.request
from pathlib import Path

VERSION = "1.2.0"

# ---------------------------------------------------------------- 收款 / 激活
PAY_ADDRESS = "0x4e517b847fb80986e656e32527eebc5fb73daf6b"
BTC_ADDRESS = "bc1q7uwx84uf474j8qfg7p77k6jpxyh05a5jng6vqy"
MIN_WEI = 5 * 10 ** 15          # 0.005 BNB / ETH
RPCS = [
    "https://bsc-dataseed.binance.org",
    "https://bsc-dataseed1.defibit.io",
    "https://rpc.ankr.com/bsc",
    "https://cloudflare-eth.com",
    "https://rpc.ankr.com/eth",
    "https://eth.llamarpc.com",
]

LICENSE_PATH = Path.home() / ".docxbatch" / "license.json"


def _rpc(url, method, params):
    body = json.dumps({"jsonrpc": "2.0", "id": 1, "method": method, "params": params}).encode()
    req = urllib.request.Request(url, data=body, headers={
        "Content-Type": "application/json", "User-Agent": "docxbatch/" + VERSION})
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read().decode("utf-8", "replace"))


def activate(tx_hash):
    tx_hash = tx_hash.strip()
    if not re.fullmatch(r"0x[0-9a-fA-F]{64}", tx_hash):
        sys.exit("[!] 交易哈希格式不对，应为 0x + 64 位十六进制")
    last = None
    for url in RPCS:
        try:
            tx = _rpc(url, "eth_getTransactionByHash", [tx_hash]).get("result")
            if not tx:
                continue
            to = (tx.get("to") or "").lower()
            value = int(tx.get("value", "0x0"), 16)
            if to != PAY_ADDRESS.lower():
                sys.exit(f"[!] 该交易收款方不是本工具地址：{to}")
            if value < MIN_WEI:
                sys.exit(f"[!] 金额不足：{value / 10**18:.6f} < {MIN_WEI / 10**18:.6f}")
            receipt = _rpc(url, "eth_getTransactionReceipt", [tx_hash]).get("result")
            if not receipt or receipt.get("status") not in ("0x1", 1):
                sys.exit("[!] 交易未确认或执行失败")
            LICENSE_PATH.parent.mkdir(parents=True, exist_ok=True)
            LICENSE_PATH.write_text(json.dumps({
                "tx": tx_hash, "chain": url, "value_wei": str(value),
                "activated_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
                "product": "docxbatch-pro", "version": VERSION,
            }, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"[+] 激活成功，Pro 功能已解锁（{value / 10**18:.6f}）")
            print(f"    授权文件：{LICENSE_PATH}")
            return
        except SystemExit:
            raise
        except Exception as e:
            last = e
            continue
    sys.exit(f"[!] 所有节点都查不到该交易，最后错误：{last}")


def is_pro():
    try:
        d = json.loads(LICENSE_PATH.read_text(encoding="utf-8-sig"))
        return d.get("product") == "docxbatch-pro"
    except Exception:
        return False


def require_pro(name):
    if is_pro():
        return
    print(f"[!] `{name}` 是 Pro 功能，需要先激活。", file=sys.stderr)
    print(f"    付款地址（EVM/BSC/ETH）：{PAY_ADDRESS}", file=sys.stderr)
    print(f"    或 BTC：{BTC_ADDRESS}", file=sys.stderr)
    print(f"    金额 ≥ {MIN_WEI / 10**18} ，付款后执行：docxbatch.py --activate <交易哈希>", file=sys.stderr)
    sys.exit(2)


# ---------------------------------------------------------------- 工具函数
def iter_docx(path):
    if isinstance(path, (list, tuple)):
        for item in path:
            yield from iter_docx(item)
        return
    p = Path(path)
    if p.is_dir():
        for f in sorted(p.rglob("*.docx")):
            if not f.name.startswith("~$"):
                yield f
    else:
        yield p


def iter_xlsx(path):
    if isinstance(path, (list, tuple)):
        for item in path:
            yield from iter_xlsx(item)
        return
    p = Path(path)
    if p.is_dir():
        for f in sorted(p.rglob("*.xlsx")):
            if not f.name.startswith("~$"):
                yield f
    else:
        yield p


def _iter_container(container, depth=0):
    """递归遍历一个容器（body / 单元格 / 页眉页脚）里的全部段落。

    表格可以任意层嵌套：版式页脚常把页码格和图例格做成嵌套表，
    只下探一层的实现会漏掉内层所有段落。
    """
    for para in container.paragraphs:
        yield para
    for tbl in container.tables:
        for row in tbl.rows:
            for cell in row.cells:
                yield from _iter_container(cell, depth + 1)


def docx_paragraphs(doc):
    """遍历正文、表格（含任意层嵌套）、页眉页脚中的所有段落。

    默认按 <w:tc> 去重：合并单元格在 row.cells 里会按跨列数重复出现，
    不去重会让 text 重复输出、replace 把命中数报成倍数、mailmerge 重复填充。
    """
    yield from docx_paragraphs_dedup(doc)


def _iter_container_dedup(container):
    """同 _iter_container，但按 <w:tc> 去重（合并单元格只算一次）。

    键必须是 lxml 元素本身而不是 id()：纵向合并的单元格在 python-docx 里
    会为每一行生成新的 _Cell 包装对象，但它们共享同一个 <w:tc> 元素，
    id() 会把这些包装对象当成不同单元格，从而漏掉整列。
    """
    seen = set()

    def walk(c):
        for para in c.paragraphs:
            yield para
        for tbl in c.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    tc = cell._tc
                    if tc in seen:
                        continue
                    seen.add(tc)
                    yield from walk(cell)

    yield from walk(container)


def docx_paragraphs_dedup(doc):
    """去重版遍历：正文 + 页眉页脚，合并单元格不重复。"""
    yield from _iter_container_dedup(doc)
    for sec in doc.sections:
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if part is None:
                continue
            yield from _iter_container_dedup(part)


# 只含这些子元素的 <w:r> 允许被清空/改写。
# 反过来，含有其它子元素（w:commentReference / w:footnoteReference / w:fldChar /
# w:drawing / w:br ...）的 run 一旦 run.text = "" 就会被 python-docx 的
# clear_content() 整颗掏空，导致批注、脚注、域代码、图片永久丢失。
_TEXT_ONLY = frozenset({"rPr", "t"})


def _is_text_only_run(run):
    """True 表示这个 run 只有格式和文字，可以安全改写。"""
    for child in run._r.iterchildren():
        if child.tag.split("}")[-1] not in _TEXT_ONLY:
            return False
    return True


def replace_in_para(para, find, to):
    """跨 run 的查找替换，且不破坏批注/脚注/域代码/图片。

    做法：只把「纯文本 run」视作可写区域。
      1. 收集所有纯文本 run，拼接它们的文字；
      2. 在拼接结果上做替换（这样被格式切碎的短语照样能匹配）；
      3. 把结果写回第一个纯文本 run，其余纯文本 run 清空；
      4. 含非文本子元素的 run 原样保留，不参与拼接、不被清空。

    这样最多丢失「纯文本 run 之间的格式差异」，不会丢任何结构化内容。
    """
    runs = para.runs
    if not runs:
        return 0
    writable = [r for r in runs if _is_text_only_run(r)]
    if not writable:
        return 0

    full = "".join(r.text for r in writable)
    if find not in full:
        return 0
    new = full.replace(find, to)
    n = full.count(find)

    first = True
    for r in writable:
        if first:
            r.text = new
            first = False
        else:
            r.text = ""
    return n


# ---------------------------------------------------------------- 免费命令
def cmd_merge(args):
    from docx import Document
    files = list(iter_docx(args.input))
    if len(files) < 2:
        sys.exit("[!] 至少需要 2 个 docx 文件")
    out = Document(str(files[0]))
    for f in files[1:]:
        src = Document(str(f))
        out.add_page_break()
        for el in src.element.body.iterchildren():
            out.element.body.append(el)
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    out.save(args.output)
    print(f"[+] 合并 {len(files)} 个文件 -> {args.output}")


def cmd_split(args):
    from docx import Document
    src = Path(args.input)
    doc = Document(str(src))
    outdir = Path(args.output)
    outdir.mkdir(parents=True, exist_ok=True)
    parts, cur, name = [], [], "part"

    def flush(idx, paras, nm):
        if not paras:
            return
        d = Document()
        for p in paras:
            d.add_paragraph(p.text)
        fp = outdir / f"{nm}-{idx:03d}.docx"
        d.save(str(fp))
        parts.append(fp)

    idx = 1
    for para in doc.paragraphs:
        style = (para.style.name or "").lower()
        if args.by == "heading1" and style.startswith("heading 1"):
            flush(idx, cur, name)
            cur = []
            idx += 1
            name = re.sub(r'[\\/:*?"<>|]', "_", para.text.strip()[:40]) or f"part{idx}"
        cur.append(para)
    flush(idx, cur, name)
    print(f"[+] 拆分为 {len(parts)} 个文件 -> {outdir}")


def cmd_replace(args):
    from docx import Document
    total_files, total_hits = 0, 0
    for f in iter_docx(args.input):
        doc = Document(str(f))
        hits = 0
        for para in docx_paragraphs(doc):
            hits += replace_in_para(para, args.find, args.to)
        if hits:
            if args.output:
                outdir = Path(args.output)
                outdir.mkdir(parents=True, exist_ok=True)
                doc.save(str(outdir / f.name))
            else:
                doc.save(str(f))
        total_files += 1
        total_hits += hits
    print(f"[+] 处理 {total_files} 个文件，替换 {total_hits} 处")


def cmd_text(args):
    from docx import Document
    for f in iter_docx(args.input):
        doc = Document(str(f))
        lines = [p.text for p in docx_paragraphs(doc)]
        text = "\n".join(l for l in lines if l.strip())
        if args.output:
            Path(args.output).parent.mkdir(parents=True, exist_ok=True)
            Path(args.output).write_text(text, encoding="utf-8")
            print(f"[+] {f.name} -> {args.output}")
        else:
            print(f"===== {f.name} =====")
            print(text)


def cmd_csv(args):
    from openpyxl import load_workbook
    outdir = Path(args.output or ".")
    outdir.mkdir(parents=True, exist_ok=True)
    n = 0
    for f in iter_xlsx(args.input):
        wb = load_workbook(str(f), data_only=True)
        for ws in wb.worksheets:
            safe = re.sub(r'[\\/:*?"<>|]', "_", ws.title)
            fp = outdir / f"{f.stem}-{safe}.csv"
            with open(fp, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                for row in ws.iter_rows(values_only=True):
                    w.writerow(["" if v is None else v for v in row])
            n += 1
            print(f"[+] {fp}")
    print(f"[+] 导出 {n} 个工作表")


# ---------------------------------------------------------------- Pro 命令
def cmd_mailmerge(args):
    require_pro("mailmerge")
    from docx import Document
    from openpyxl import load_workbook

    wb = load_workbook(args.data, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        sys.exit("[!] 数据表至少要有表头 + 1 行数据")
    headers = [str(h).strip() for h in rows[0]]
    outdir = Path(args.output)
    outdir.mkdir(parents=True, exist_ok=True)
    n = 0
    for i, row in enumerate(rows[1:], start=1):
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        doc = Document(args.template)
        mapping = {headers[j]: ("" if row[j] is None else str(row[j]))
                   for j in range(min(len(headers), len(row)))}
        for para in docx_paragraphs(doc):
            full = "".join(r.text for r in para.runs)
            new = full
            for k, v in mapping.items():
                new = new.replace("{{" + k + "}}", v)
            if new != full and para.runs:
                para.runs[0].text = new
                for r in para.runs[1:]:
                    r.text = ""
        key = next((mapping[h] for h in headers if h in ("name", "姓名", "名称")), str(i))
        fp = outdir / f"{re.sub(r'[\\/:*?"<>|]', '_', key)}.docx"
        doc.save(str(fp))
        n += 1
    print(f"[+] 生成 {n} 个文档 -> {outdir}")


def cmd_xlsxmerge(args):
    require_pro("xlsxmerge")
    from openpyxl import Workbook, load_workbook
    out = Workbook()
    out.remove(out.active)
    n = 0
    for f in iter_xlsx(args.input):
        wb = load_workbook(str(f), data_only=True)
        for ws in wb.worksheets:
            title = re.sub(r'[\\/:*?\[\]]', "_", f"{f.stem[:20]}-{ws.title}")[:31]
            ns = out.create_sheet(title)
            for row in ws.iter_rows(values_only=True):
                ns.append(list(row))
            n += 1
    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    out.save(args.output)
    print(f"[+] 合并 {n} 个工作表 -> {args.output}")


def cmd_normalize(args):
    require_pro("normalize")
    from docx import Document
    from docx.shared import Pt
    from docx.oxml.ns import qn
    n = 0
    for f in iter_docx(args.input):
        doc = Document(str(f))
        for para in docx_paragraphs(doc):
            for run in para.runs:
                if args.font:
                    run.font.name = args.font
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), args.font)
                if args.size:
                    run.font.size = Pt(args.size)
        if args.line_spacing:
            for para in doc.paragraphs:
                para.paragraph_format.line_spacing = args.line_spacing
        if args.output:
            outdir = Path(args.output)
            outdir.mkdir(parents=True, exist_ok=True)
            doc.save(str(outdir / f.name))
        else:
            doc.save(str(f))
        n += 1
    print(f"[+] 统一格式 {n} 个文件")


# ---------------------------------------------------------------- CLI
def main():
    ap = argparse.ArgumentParser(prog="docxbatch", description="批量处理 Word / Excel")
    ap.add_argument("--version", action="version", version=f"docxbatch {VERSION}")
    ap.add_argument("--activate", metavar="TXHASH", help="链上付款后激活 Pro")
    ap.add_argument("--status", action="store_true", help="查看授权状态")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("merge", help="合并多个 docx")
    p.add_argument("input", nargs="+")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_merge)

    p = sub.add_parser("split", help="拆分 docx")
    p.add_argument("input")
    p.add_argument("--by", default="heading1", choices=["heading1"])
    p.add_argument("-o", "--output", default="split_out")
    p.set_defaults(fn=cmd_split)

    p = sub.add_parser("replace", help="批量查找替换")
    p.add_argument("input")
    p.add_argument("--find", required=True)
    p.add_argument("--to", required=True)
    p.add_argument("-o", "--output", help="输出目录；省略则原地覆盖")
    p.set_defaults(fn=cmd_replace)

    p = sub.add_parser("text", help="提取文本")
    p.add_argument("input")
    p.add_argument("-o", "--output")
    p.set_defaults(fn=cmd_text)

    p = sub.add_parser("csv", help="xlsx 导出 csv")
    p.add_argument("input")
    p.add_argument("-o", "--output")
    p.set_defaults(fn=cmd_csv)

    p = sub.add_parser("mailmerge", help="[Pro] 表格数据套打模板")
    p.add_argument("template")
    p.add_argument("data")
    p.add_argument("-o", "--output", default="merge_out")
    p.set_defaults(fn=cmd_mailmerge)

    p = sub.add_parser("xlsxmerge", help="[Pro] 合并多个 xlsx")
    p.add_argument("input")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_xlsxmerge)

    p = sub.add_parser("normalize", help="[Pro] 统一字体字号行距")
    p.add_argument("input")
    p.add_argument("--font")
    p.add_argument("--size", type=float)
    p.add_argument("--line-spacing", type=float)
    p.add_argument("-o", "--output")
    p.set_defaults(fn=cmd_normalize)

    args = ap.parse_args()
    if args.activate:
        activate(args.activate)
        return
    if args.status:
        print("PRO: 已激活" if is_pro() else "PRO: 未激活")
        print(f"付款地址: {PAY_ADDRESS}")
        return
    if not getattr(args, "fn", None):
        ap.print_help()
        return
    args.fn(args)


if __name__ == "__main__":
    main()
