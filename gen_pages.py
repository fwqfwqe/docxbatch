#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 docxbatch 的 SEO 落地页矩阵（GitHub Pages 静态站）。

每页都是真实可用的教程内容 + 明确的下载入口，不是关键词堆砌。
输出：docs/*.html、docs/sitemap.xml、docs/robots.txt
"""
import html
import json
from pathlib import Path

DOCS = Path(__file__).resolve().parent / "docs"
DOCS.mkdir(parents=True, exist_ok=True)

REPO = "https://github.com/fwqfwqe/docxbatch"
BASE = "https://fwqfwqe.github.io/docxbatch"
PAY = "0x4e517b847fb80986e656e32527eebc5fb73daf6b"
BTC = "bc1q7uwx84uf474j8qfg7p77k6jpxyh05a5jng6vqy"

CSS = """
:root{--bg:#0f1115;--panel:#171a21;--line:#262b36;--fg:#e6e9ef;--dim:#9aa4b2;--acc:#4f8cff}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.7 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif}
.wrap{max-width:860px;margin:0 auto;padding:44px 22px 80px}
h1{font-size:32px;line-height:1.25;margin:0 0 10px}
.lead{color:var(--dim);font-size:17px;margin:0 0 26px}
h2{font-size:21px;margin:38px 0 10px}
pre{background:var(--panel);border:1px solid var(--line);border-radius:9px;padding:15px;overflow-x:auto;font:13.5px/1.6 ui-monospace,Menlo,Consolas,monospace;color:#cfd6e4}
code{font:13.5px ui-monospace,Menlo,Consolas,monospace;background:#1e2330;padding:2px 6px;border-radius:5px;color:#bcd2ff}
.cta{margin:30px 0}
.btn{display:inline-block;padding:11px 20px;border-radius:8px;background:var(--acc);color:#fff;text-decoration:none;font-weight:600}
ul{padding-left:20px;color:var(--dim)}li{margin:5px 0}
nav{margin:0 0 28px;font-size:14px;color:var(--dim)}
nav a{color:var(--acc);text-decoration:none;margin-right:14px}
.addr{font:13px ui-monospace,Menlo,Consolas,monospace;background:#11141b;border:1px solid var(--line);border-radius:7px;padding:9px 11px;word-break:break-all;margin:8px 0}
footer{margin-top:60px;padding-top:20px;border-top:1px solid var(--line);color:var(--dim);font-size:13.5px}
a{color:var(--acc)}
"""

# (slug, title, h1, lead, 问题描述, 解决步骤[(小标题, 说明, 命令)], 关键词)
PAGES = [
    ("merge-docx", "如何合并多个 Word 文档为一个文件 | docxbatch",
     "如何合并多个 Word 文档",
     "把几十个 .docx 合成一个文件，不用打开 Word 一个个复制粘贴。",
     "手动合并文档的痛点：格式错乱、页眉页脚丢失、编号重排、插入分页符要手动做。",
     [("一条命令合并",
       "把要合并的文件都列出来，docxbatch 会按顺序拼接并自动插入分页符。",
       "python docxbatch.py merge a.docx b.docx c.docx -o all.docx"),
      ("整个目录一起合并",
       "直接传目录，脚本会递归找出里面所有 .docx（跳过 Word 临时文件 ~$ 开头）。",
       "python docxbatch.py merge ./contracts -o all.docx")],
     ["合并word文档", "批量合并docx", "word合并工具", "python合并docx", "docx merge command line"]),

    ("split-docx-by-heading", "按标题把 Word 拆成多个文件 | docxbatch",
     "按一级标题拆分 Word 文档",
     "一份上百页的方案，按章节切成独立文件，文件名自动用标题命名。",
     "长文档需要分发给不同的人，或者要按章节归档时，手动复制粘贴极其耗时且容易漏页。",
     [("按一级标题拆分",
       "脚本扫描所有 Heading 1 段落，每遇到一个就切一刀，输出文件名取标题前 40 字。",
       "python docxbatch.py split report.docx -o ./chapters"),
      ("拆分结果",
       "输出形如 01-项目背景.docx、02-实施方案.docx，序号自动补零。",
       "# 输出目录结构\nchapters/\n  项目背景-001.docx\n  实施方案-002.docx")],
     ["word拆分", "按标题拆分docx", "docx split heading", "批量拆分word", "word按章节拆分"]),

    ("batch-find-replace-word", "Word 批量查找替换（跨格式也能换）| docxbatch",
     "Word 批量查找替换",
     "正文、表格、页眉页脚全覆盖，被格式切成多段的文字也能正确替换。",
     "Word 自带的查找替换有个常见坑：一段文字如果中间改了格式（加粗、换字体），就会被拆成多个 run，自带替换找不到。docxbatch 先合并段落内所有 run 的文本再替换，然后写回第一个 run，跨格式片段照样能换。",
     [("替换单个文件",
       "不带 -o 就原地覆盖，谨慎使用。",
       "python docxbatch.py replace contract.docx --find \"甲方\" --to \"委托方\""),
      ("批量替换整个目录",
       "带 -o 输出到新目录，原文件保持不动，更安全。",
       "python docxbatch.py replace ./contracts --find \"甲方\" --to \"委托方\" -o ./output"),
      ("覆盖范围",
       "正文段落 + 所有表格单元格 + 页眉 + 页脚 + 首页页眉页脚，全部会扫到。",
       "# 替换统计输出\n[+] 处理 128 个文件，替换 1536 处")],
     ["word批量替换", "docx find replace", "word查找替换工具", "批量修改word文字", "python docx replace"]),

    ("extract-text-from-docx", "从 Word 提取纯文本（含表格和页眉页脚）| docxbatch",
     "从 Word 提取纯文本",
     "把 .docx 变成能直接喂给脚本、搜索、diff 的纯文本。",
     "python-docx 的 doc.paragraphs 只拿到正文，表格和页眉页脚里的内容会漏掉。docxbatch 遍历正文、表格、页眉、页脚所有段落，一次性提全。",
     [("打印到终端",
       "直接看内容。",
       "python docxbatch.py text report.docx"),
      ("保存成 txt",
       "方便后续 grep / diff / 导入数据库。",
       "python docxbatch.py text report.docx -o report.txt"),
      ("整个目录批量提取",
       "递归处理目录下所有 docx。",
       "python docxbatch.py text ./docs -o ./txt")],
     ["docx提取文本", "word转txt", "docx to text python", "提取word表格文字", "批量word转文本"]),

    ("xlsx-to-csv", "Excel 导出 CSV（UTF-8-BOM 不乱码）| docxbatch",
     "Excel 转 CSV",
     "每个工作表导出成一个 CSV，Excel 双击打开中文不乱码。",
     "直接用 UTF-8 存 CSV，Windows 上的 Excel 打开会显示乱码。docxbatch 用 UTF-8-BOM 编码，Excel 能正确识别，同时脚本也能正常读。",
     [("导出单个文件",
       "每个工作表一个 CSV，文件名 = 表格名-工作表名。",
       "python docxbatch.py csv book.xlsx -o ./csvs"),
      ("整个目录",
       "递归找出所有 .xlsx 并逐表导出。",
       "python docxbatch.py csv ./reports -o ./csvs"),
      ("只取值不取公式",
       "用 data_only 模式读取，拿到的是公式计算结果而不是公式本身。",
       "# 导出示例\ncsvs/\n  book-客户.csv\n  book-订单.csv")],
     ["xlsx转csv", "excel导出csv", "excel批量转csv", "openpyxl csv", "csv中文乱码"]),

    ("mail-merge-word-excel", "用 Excel 数据批量生成 Word 文档（邮件合并）| docxbatch",
     "Excel 数据套打 Word 模板",
     "一行数据一份文档，几百份合同、通知书、成绩单一分钟生成。",
     "Word 自带的邮件合并功能在跨格式占位符上经常失效，而且必须开着 Word。docxbatch 的 mailmerge 用 {{字段}} 占位，跨 run 也能正确填充。",
     [("准备模板",
       "在 Word 里写好模板，用 {{字段名}} 做占位符，字段名要和 Excel 表头一致。",
       "尊敬的 {{姓名}}：\n您所在的 {{公司}} 本期金额为 {{金额}} 元。"),
      ("准备数据表",
       "Excel 第一行是表头（姓名 / 公司 / 金额），第二行起是数据。",
       "姓名 | 公司 | 金额\n张三 | 甲公司 | 12000\n李四 | 乙公司 | 8800"),
      ("生成",
       "每行数据生成一个 docx，文件名优先取「姓名」「名称」字段。",
       "python docxbatch.py mailmerge tpl.docx data.xlsx -o ./output")],
     ["word邮件合并", "excel批量生成word", "mail merge python", "批量生成合同", "docx模板填充"]),

    ("merge-xlsx", "合并多个 Excel 文件的所有工作表 | docxbatch",
     "合并多个 Excel 文件",
     "把一堆 .xlsx 的所有工作表并进一个新文件，每个表保留原名。",
     "手工复制工作表要一个个来，还要处理重名。docxbatch 自动给工作表加文件名前缀避免冲突，Excel 的 31 字符工作表名限制也做了截断。",
     [("合并整个目录",
       "递归找出所有 xlsx，全部工作表并入一个文件。",
       "python docxbatch.py xlsxmerge ./reports -o all.xlsx"),
      ("工作表命名规则",
       "格式为「文件名-工作表名」，超过 31 字符自动截断，非法字符替换成下划线。",
       "# 结果\nall.xlsx\n  2024Q1-销售\n  2024Q2-销售\n  2024Q3-销售")],
     ["合并excel", "xlsx合并", "多个excel合并成一个", "批量合并工作表", "openpyxl合并"]),

    ("normalize-docx-format", "批量统一 Word 字体字号行距 | docxbatch",
     "批量统一 Word 格式",
     "救回格式混乱的文档：一次设定字体、字号、行距，全目录生效。",
     "多人协作的文档往往字体字号各不相同，交上去之前要统一。逐个文件手工改不现实。",
     [("统一字体和字号",
       "同时设置西文字体和中文（eastAsia）字体，避免中文字体不生效。",
       "python docxbatch.py normalize ./docs --font \"宋体\" --size 12"),
      ("加行距",
       "行距可以一起设。",
       "python docxbatch.py normalize ./docs --font \"宋体\" --size 12 --line-spacing 1.5"),
      ("输出到新目录",
       "带 -o 保留原文件。",
       "python docxbatch.py normalize ./docs --font \"宋体\" --size 12 -o ./fixed")],
     ["word统一格式", "批量修改字体", "docx字体设置", "word批量调整行距", "python docx font"]),

    ("docx-batch-processing-python", "用 Python 批量处理 Word 文档 | docxbatch",
     "用 Python 批量处理 Word",
     "不需要写代码，命令行一条条跑完合并、拆分、替换、提取。",
     "python-docx 很好用，但每次处理不同任务都要写一遍脚本。docxbatch 把常见操作封装成子命令，直接在终端调用。",
     [("安装",
       "只有两个依赖，没有构建步骤。",
       "pip install python-docx openpyxl"),
      ("全部命令",
       "5 个免费命令 + 3 个 Pro 命令。",
       "python docxbatch.py --help\npython docxbatch.py --status"),
      ("所有命令都支持传目录",
       "递归处理，不用自己写循环。",
       "python docxbatch.py replace ./docs --find 旧 --to 新 -o ./out")],
     ["python word批量处理", "python-docx教程", "docx命令行工具", "批量处理word脚本", "办公自动化python"]),

    ("word-automation-cli", "Word 办公自动化命令行工具 | docxbatch",
     "Word 办公自动化 CLI",
     "单文件、跨平台、零配置，Windows / macOS / Linux 都能跑。",
     "很多 Word 处理工具要装 Office、要图形界面、要在特定系统上跑。docxbatch 只是一个 .py 文件，Python 3.8+ 即可。",
     [("跨平台",
       "纯 Python 实现，无二进制依赖。",
       "python docxbatch.py --version"),
      ("放进 CI / 定时任务",
       "非交互式，退出码规范（成功 0，Pro 未激活 2），可以直接写进脚本。",
       "python docxbatch.py csv ./in -o ./out && echo done"),
      ("不联网",
       "除了 --activate 验证链上交易，所有命令纯本地运行。",
       "python docxbatch.py text report.docx -o report.txt")],
     ["word命令行工具", "办公自动化cli", "docx batch tool", "跨平台word处理", "文档批处理工具"]),

    ("csv-export-utf8-bom", "CSV 中文乱码怎么解决（UTF-8 BOM）| docxbatch",
     "解决 CSV 在 Excel 里中文乱码",
     "导出用 UTF-8-BOM，Excel 双击就能正确显示中文。",
     "用 Python 的 csv 模块直接写 UTF-8，Windows Excel 会按 GBK 解读，中文全是乱码。加 BOM（EF BB BF）后 Excel 会识别为 UTF-8，脚本读取时用 utf-8-sig 也能兼容。",
     [("导出带 BOM 的 CSV",
       "docxbatch 的 csv 命令默认就是 UTF-8-BOM。",
       "python docxbatch.py csv book.xlsx -o ./csvs"),
      ("脚本读取时兼容",
       "读的时候用 utf-8-sig 会自动吃掉 BOM。",
       "import csv\nwith open('a.csv', encoding='utf-8-sig') as f:\n    for row in csv.reader(f): print(row)")],
     ["csv中文乱码", "utf8 bom excel", "excel打开csv乱码", "csv编码问题", "python csv编码"]),
]

FAQ = [
    ("docxbatch 免费吗？",
     "5 个命令（merge / split / replace / text / csv）完全免费，MIT 开源。3 个进阶命令（mailmerge / xlsxmerge / normalize）是 Pro，一次性买断 0.005 BNB/ETH，无订阅无账号。"),
    ("会联网吗？",
     "只有 --activate 会联网查一次链上交易。其余命令纯本地，不发任何请求。"),
    ("Pro 激活是怎么验证的？",
     "用你给的交易哈希向公共 RPC 节点查 eth_getTransactionByHash，核对收款地址、金额、receipt 状态，三项全过才写本地授权文件。不通过会明确报原因。"),
    ("授权文件在哪？",
     "~/.docxbatch/license.json（Windows 是 %USERPROFILE%\\.docxbatch\\license.json）。重装系统后重新激活即可。"),
    ("支持 .doc 老格式吗？",
     "不支持。python-docx 只能处理 .docx（OOXML）。.doc 需要先用 LibreOffice 或 Word 转成 .docx。"),
    ("会破坏原文件吗？",
     "不带 -o 的 replace 和 normalize 是原地覆盖，其余命令都输出到新位置。建议先用 -o 跑一遍确认结果。"),
    ("处理几百个文件会卡吗？",
     "不会。命令是流式处理，一次只打开一个文件，处理完就释放。"),
    ("能在 Linux 服务器上跑吗？",
     "可以。纯 Python，无图形界面依赖。"),
]


def render_page(slug, title, h1, lead, problem, steps, keywords):
    nav = "".join(f'<a href="{s}.html">{html.escape(h)}</a>' for s, h, _, _, _, _, _ in
                  [(p[0], p[2], None, None, None, None, None) for p in PAGES][:6])
    steps_html = ""
    for sub, desc, cmd in steps:
        steps_html += f"<h2>{html.escape(sub)}</h2>\n<p>{html.escape(desc)}</p>\n<pre><code>{html.escape(cmd)}</code></pre>\n"
    kw = "".join(f"<li>{html.escape(k)}</li>" for k in keywords)
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="description" content="{html.escape(lead)}">
<meta name="keywords" content="{html.escape(','.join(keywords))}">
<link rel="canonical" href="{BASE}/{slug}.html">
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
<nav><a href="./">← docxbatch 首页</a>{nav}</nav>
<h1>{html.escape(h1)}</h1>
<p class="lead">{html.escape(lead)}</p>
<p>{html.escape(problem)}</p>
{steps_html}
<div class="cta"><a class="btn" href="{REPO}">下载 docxbatch（开源免费）</a></div>
<h2>Pro 进阶命令</h2>
<p>mailmerge / xlsxmerge / normalize 三个命令是一次性买断，无订阅无账号：</p>
<div class="addr">{PAY}</div>
<div class="addr">{BTC}</div>
<p>付款后执行 <code>python docxbatch.py --activate &lt;交易哈希&gt;</code>，工具直接查链上记录验证。</p>
<h2>相关关键词</h2>
<ul>{kw}</ul>
<footer>
<a href="./">docxbatch 首页</a> · <a href="{REPO}">GitHub 源码</a> · MIT License
</footer>
</div>
</body>
</html>
"""


def render_faq():
    items = "".join(
        f"<h2>{html.escape(q)}</h2>\n<p>{html.escape(a)}</p>\n" for q, a in FAQ)
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>docxbatch 常见问题 | 免费命令、Pro 激活、跨平台</title>
<meta name="description" content="docxbatch 常见问题：免费命令有哪些、Pro 怎么激活、会不会联网、支不支持 .doc、会不会破坏原文件。">
<link rel="canonical" href="{BASE}/faq.html">
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
<nav><a href="./">← docxbatch 首页</a></nav>
<h1>常见问题</h1>
<p class="lead">关于免费版、Pro 激活、兼容性、文件安全的问题。</p>
{items}
<div class="cta"><a class="btn" href="{REPO}">下载 docxbatch</a></div>
<footer><a href="./">docxbatch 首页</a> · <a href="{REPO}">GitHub 源码</a> · MIT License</footer>
</div>
</body>
</html>
"""


def main():
    written = []
    for slug, title, h1, lead, problem, steps, keywords in PAGES:
        p = DOCS / f"{slug}.html"
        p.write_text(render_page(slug, title, h1, lead, problem, steps, keywords),
                     encoding="utf-8")
        written.append(slug)
    (DOCS / "faq.html").write_text(render_faq(), encoding="utf-8")
    written.append("faq")

    urls = [f"{BASE}/"] + [f"{BASE}/{s}.html" for s in written]
    sm = ['<?xml version="1.0" encoding="UTF-8"?>',
          '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']
    for u in urls:
        sm.append(f"<url><loc>{u}</loc><changefreq>weekly</changefreq><priority>0.8</priority></url>")
    sm.append("</urlset>")
    (DOCS / "sitemap.xml").write_text("\n".join(sm), encoding="utf-8")
    (DOCS / "robots.txt").write_text(
        f"User-agent: *\nAllow: /\nSitemap: {BASE}/sitemap.xml\n", encoding="utf-8")

    print(json.dumps({"pages": len(written), "slugs": written,
                      "sitemap_urls": len(urls)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
