#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 docxbatch 英文长尾落地页（覆盖英文搜索词）。

输出：docs/en/*.html、docs/en/sitemap.xml
每页都是真实可用的教程内容 + 下载入口，不是关键词堆砌。
"""
import html
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DOCS = ROOT / "docs" / "en"
DOCS.mkdir(parents=True, exist_ok=True)

REPO = "https://github.com/fwqfwqe/docxbatch"
BASE = "https://fwqfwqe.github.io/docxbatch/en"
PAY = "0x4e517b847fb80986e656e32527eebc5fb73daf6b"
BTC = "bc1q7uwx84uf474j8qfg7p77k6jpxyh05a5jng6vqy"

CSS = """
:root{--bg:#0f1115;--panel:#171a21;--line:#262b36;--fg:#e6e9ef;--dim:#9aa4b2;--acc:#4f8cff}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.7 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif}
.wrap{max-width:860px;margin:0 auto;padding:44px 22px 80px}
h1{font-size:32px;line-height:1.25;margin:0 0 10px}
.lead{color:var(--dim);font-size:17px;margin:0 0 26px}
h2{font-size:21px;margin:38px 0 10px}
pre{background:var(--panel);border:1px solid var(--line);border-radius:9px;padding:15px;overflow-x:auto;font:13.5px/1.6 ui-monospace,Menlo,Consolas,monospace;color:#cfd6e4}
code{font:13.5px ui-monospace,Menlo,Consolas,monospace;background:#1e2330;padding:2px 6px;border-radius:5px;color:#bcd2ff}
pre code{background:none;padding:0;color:inherit}
.cta{margin:30px 0}
.btn{display:inline-block;padding:11px 20px;border-radius:8px;background:var(--acc);color:#fff;text-decoration:none;font-weight:600}
ul{padding-left:20px;color:var(--dim)}li{margin:5px 0}
nav{margin:0 0 28px;font-size:14px;color:var(--dim)}
nav a{color:var(--acc);text-decoration:none;margin-right:14px}
.addr{font:13px ui-monospace,Menlo,Consolas,monospace;background:#11141b;border:1px solid var(--line);border-radius:7px;padding:9px 11px;word-break:break-all;margin:8px 0}
footer{margin-top:60px;padding-top:20px;border-top:1px solid var(--line);color:var(--dim);font-size:13.5px}
a{color:var(--acc)}
table{width:100%;border-collapse:collapse;margin-top:8px;font-size:15px}
th,td{text-align:left;padding:9px 12px;border-bottom:1px solid var(--line)}
th{color:var(--dim);font-weight:600}
"""

# (slug, title, h1, lead, problem, steps[(h2, para, code)], keywords)
PAGES = [
    ("merge-docx-command-line", "Merge Multiple Word Documents from the Command Line | docxbatch",
     "Merge multiple Word documents from the command line",
     "Concatenate dozens of .docx files into one, with page breaks inserted automatically — no Word required.",
     "Merging by hand means copy-pasting, fixing broken numbering, and re-inserting page breaks one at a time. If you also need headers and footers to survive, it gets worse. docxbatch appends the body elements of each source document in order and inserts a page break between them.",
     [("Merge specific files",
       "List the files in the order you want them appended.",
       "docxbatch merge a.docx b.docx c.docx -o all.docx"),
      ("Merge a whole folder",
       "Pass a directory and it recurses, picking up every .docx and skipping Word's ~$ temp files.",
       "docxbatch merge ./contracts -o all.docx"),
      ("Run it in a script",
       "Non-interactive, exit code 0 on success — safe inside CI or a scheduled job.",
       "docxbatch merge ./in -o ./out/all.docx && echo merged")],
     ["merge docx", "combine word documents command line", "merge word files python",
      "docx merge cli", "concatenate docx"]),

    ("split-docx-by-heading", "Split a Word Document by Heading | docxbatch",
     "Split a .docx by Heading 1",
     "Cut a long document into per-chapter files, named automatically from each heading.",
     "When you need to hand different chapters to different people, or archive a proposal by section, splitting by hand is slow and easy to get wrong at page boundaries.",
     [("Split by Heading 1",
       "The tool scans for Heading 1 paragraphs and cuts at each one. Output filenames take the first 40 characters of the heading.",
       "docxbatch split report.docx -o ./chapters"),
      ("What you get",
       "One file per chapter, with the index zero-padded so they sort correctly.",
       "chapters/\n  Background-001.docx\n  Implementation-002.docx\n  Budget-003.docx")],
     ["split docx", "split word document by heading", "python docx split",
      "break docx into multiple files", "docx split cli"]),

    ("find-replace-docx-cross-run", "Find and Replace in .docx Across Formatting Runs | docxbatch",
     "Find and replace in .docx (even across formatting runs)",
     "Word's own find/replace misses phrases split across runs. docxbatch joins the runs first, so it always matches.",
     "This is the classic python-docx gotcha. A paragraph's text is stored in runs, and any formatting change — bold, a different font, a spell-check split — breaks the phrase into separate runs. `paragraph.text.replace()` on individual runs silently fails. docxbatch concatenates all run text, does the replacement, writes the result into the first run and blanks the rest, preserving the first run's formatting.",
     [("Replace in one file, in place",
       "No -o means overwrite. Use with care.",
       "docxbatch replace contract.docx --find \"Acme Inc\" --to \"Globex Ltd\""),
      ("Replace across a folder, safely",
       "With -o the originals are untouched and results land in a new directory.",
       "docxbatch replace ./contracts --find \"Acme Inc\" --to \"Globex Ltd\" -o ./output"),
      ("What gets covered",
       "Body paragraphs, every table cell, headers, footers, and first-page headers/footers.",
       "$ docxbatch replace ./contracts --find Acme --to Globex -o ./out\n[+] processed 128 files, 1536 replacements")],
     ["find replace docx", "python-docx replace across runs", "docx find and replace command line",
      "batch replace word text", "docx replace not working"]),

    ("extract-text-from-docx", "Extract Plain Text from .docx Including Tables | docxbatch",
     "Extract plain text from .docx",
     "Turn .docx into plain text you can grep, diff, or feed to a script — tables and headers included.",
     "`Document.paragraphs` in python-docx only returns body paragraphs. Anything inside a table, header, or footer is invisible to it. docxbatch walks the body, every table cell, and every header/footer paragraph, so nothing is silently dropped.",
     [("Print to stdout",
       "Quick look at the contents.",
       "docxbatch text report.docx"),
      ("Write to a file",
       "Ready for grep, diff, or ingestion.",
       "docxbatch text report.docx -o report.txt"),
      ("Batch a folder",
       "Recurses and processes every .docx it finds.",
       "docxbatch text ./docs -o ./txt")],
     ["extract text from docx", "docx to txt command line", "python docx extract text tables",
      "convert word to plain text cli", "read docx text"]),

    ("xlsx-to-csv-utf8-bom", "Export Excel to CSV Without Mojibake (UTF-8 BOM) | docxbatch",
     "Export .xlsx to CSV without mojibake",
     "One CSV per worksheet, encoded UTF-8-BOM so Excel on Windows opens it correctly.",
     "Write CSV as plain UTF-8 and Excel on Windows decodes it as GBK — Chinese, Japanese and accented characters all turn into garbage. A UTF-8 BOM (EF BB BF) makes Excel detect UTF-8, while `utf-8-sig` readers in scripts consume it transparently.",
     [("Export one workbook",
       "One CSV per sheet, named <workbook>-<sheet>.csv.",
       "docxbatch csv book.xlsx -o ./csvs"),
      ("Batch a folder",
       "Every .xlsx in the tree, every worksheet in each.",
       "docxbatch csv ./reports -o ./csvs"),
      ("Values, not formulas",
       "Read with data_only=True, so you get computed results rather than formula strings.",
       "csvs/\n  book-Customers.csv\n  book-Orders.csv"),
      ("Reading the output in Python",
       "utf-8-sig strips the BOM for you.",
       "import csv\nwith open('book-Customers.csv', encoding='utf-8-sig') as f:\n    for row in csv.reader(f):\n        print(row)")],
     ["xlsx to csv", "excel to csv command line", "csv utf8 bom excel",
      "excel csv mojibake", "openpyxl export csv"]),

    ("mail-merge-word-excel-python", "Mail Merge Word Templates from Excel Data | docxbatch",
     "Mail merge Word templates from Excel data",
     "One document per spreadsheet row — hundreds of contracts, notices or certificates in a minute.",
     "Word's built-in mail merge needs Word open, breaks on placeholders split across formatting runs, and is awkward to automate. docxbatch uses {{field}} placeholders and does the same run-joining trick as its replace command, so placeholders always match.",
     [("Write the template",
       "Use {{field}} placeholders. Field names must match the spreadsheet header row.",
       "Dear {{name}},\n\nYour invoice for {{company}} totals {{amount}}."),
      ("Prepare the data",
       "Row 1 is the header (name / company / amount). Rows 2+ are records.",
       "name    | company | amount\nAlice   | Acme    | 12000\nBob     | Globex  | 8800"),
      ("Generate",
       "One .docx per data row. The filename prefers a 'name' / '名称' column when present.",
       "docxbatch mailmerge tpl.docx data.xlsx -o ./output")],
     ["mail merge word excel", "python mail merge docx", "batch generate word documents",
      "excel to word template", "docx mailmerge cli"]),

    ("merge-multiple-xlsx-files", "Merge Multiple Excel Files Into One Workbook | docxbatch",
     "Merge multiple .xlsx files into one workbook",
     "Pull every worksheet from a pile of workbooks into a single file, with names de-duplicated.",
     "Copying sheets by hand is one-by-one and collides on duplicate sheet names. docxbatch prefixes each sheet with its source filename, and truncates to Excel's 31-character sheet-name limit while stripping characters Excel rejects.",
     [("Merge a folder",
       "Recurses and collects every worksheet from every .xlsx.",
       "docxbatch xlsxmerge ./reports -o all.xlsx"),
      ("Naming rule",
       "<filename>-<sheetname>, truncated to 31 chars, illegal characters replaced with underscores.",
       "all.xlsx\n  2024Q1-Sales\n  2024Q2-Sales\n  2024Q3-Sales")],
     ["merge xlsx", "combine excel files command line", "merge excel workbooks python",
      "openpyxl merge workbooks", "consolidate spreadsheets"]),

    ("normalize-docx-font-spacing", "Batch-Set Font, Size and Line Spacing in Word | docxbatch",
     "Batch-set font, size and line spacing",
     "Rescue documents that went through too many hands — one command sets the style for a whole folder.",
     "Collaborative documents drift: everyone has their own font and spacing. Fixing them one file at a time is not realistic once you have more than a handful.",
     [("Set font and size",
       "Sets both the Latin font and the eastAsia font, so CJK text actually changes too.",
       "docxbatch normalize ./docs --font \"Times New Roman\" --size 12"),
      ("Add line spacing",
       "Line spacing can be set in the same pass.",
       "docxbatch normalize ./docs --font \"Times New Roman\" --size 12 --line-spacing 1.5"),
      ("Keep the originals",
       "Pass -o to write to a new folder.",
       "docxbatch normalize ./docs --font \"Times New Roman\" --size 12 -o ./fixed")],
     ["batch change word font", "normalize docx formatting", "set docx font size python",
      "word line spacing batch", "docx style normalize"]),

    ("batch-process-word-documents-python", "Batch Process Word Documents With Python (No Code) | docxbatch",
     "Batch process Word documents with Python — without writing code",
     "python-docx is great, but every new task means another script. docxbatch wraps the common jobs as subcommands.",
     "You end up rewriting the same boilerplate: loop the folder, skip temp files, open, transform, save. docxbatch already does all of it, and every command accepts a directory.",
     [("Install",
       "Two dependencies, no build step.",
       "pip install python-docx openpyxl"),
      ("Or install the CLI entry point",
       "Adds a global docxbatch command.",
       "pip install git+https://github.com/fwqfwqe/docxbatch.git\ndocxbatch --status"),
      ("All commands",
       "Five free, three Pro.",
       "docxbatch --help"),
      ("Directories just work",
       "No manual loops.",
       "docxbatch replace ./docs --find old --to new -o ./out")],
     ["batch process word documents", "python-docx batch", "docx command line tool",
      "office automation python cli", "automate word documents"]),

    ("office-automation-cli-cross-platform", "A Cross-Platform Office Automation CLI | docxbatch",
     "A cross-platform office automation CLI",
     "Single file, zero config. Runs the same on Windows, macOS and Linux — and in CI.",
     "Most document tooling assumes Office is installed, or ships a GUI, or only works on one OS. docxbatch is one .py file on top of python-docx and openpyxl.",
     [("No binary dependencies",
       "Pure Python.",
       "docxbatch --version"),
      ("CI friendly",
       "Non-interactive with meaningful exit codes: 0 success, 2 Pro not activated.",
       "docxbatch csv ./in -o ./out && echo done"),
      ("Local only",
       "Apart from --activate, which does a single chain lookup, nothing touches the network.",
       "docxbatch text report.docx -o report.txt")],
     ["office automation cli", "docx tool linux", "cross platform word processing",
      "document batch tool", "headless office automation"]),

    ("python-docx-replace-text-not-working", "python-docx replace() Not Working? Fix for Split Runs | docxbatch",
     "python-docx replace() is not working — and how to fix it",
     "The usual cause: your search string is split across runs. Here is why, and a tool that handles it.",
     "When you call `run.text.replace(old, new)` on individual runs, it fails whenever Word split the phrase. Word splits runs on any formatting change, and also on spell-check and revision tracking. So 'Acme Inc' may be stored as 'Acme ' + 'Inc' in two runs, and no single run contains the full string.",
     [("The fragile version",
       "Only works when the whole phrase sits in one run.",
       "for run in para.runs:\n    run.text = run.text.replace('Acme Inc', 'Globex Ltd')"),
      ("The robust version",
       "Join, replace, write back to the first run, blank the rest.",
       "full = ''.join(r.text for r in para.runs)\nif 'Acme Inc' in full:\n    para.runs[0].text = full.replace('Acme Inc', 'Globex Ltd')\n    for r in para.runs[1:]:\n        r.text = ''"),
      ("Or skip the code",
       "docxbatch already does this, plus tables and headers/footers.",
       "docxbatch replace ./docs --find \"Acme Inc\" --to \"Globex Ltd\" -o ./out")],
     ["python-docx replace not working", "docx runs split text", "python docx replace across runs",
      "docx paragraph runs problem", "python-docx find replace"]),

    ("csv-chinese-garbled-excel", "CSV Opens as Garbage in Excel? Use UTF-8 BOM | docxbatch",
     "CSV opens as garbage in Excel — use UTF-8 BOM",
     "Plain UTF-8 CSV gets decoded as GBK by Excel on Windows. A three-byte BOM fixes it.",
     "Excel does not sniff the encoding. On Windows it falls back to the ANSI code page, so UTF-8 bytes render as mojibake. Prepending EF BB BF makes Excel switch to UTF-8. Script readers using `utf-8-sig` consume the BOM transparently, so you lose nothing.",
     [("Export with BOM",
       "docxbatch csv does this by default.",
       "docxbatch csv book.xlsx -o ./csvs"),
      ("Do it yourself",
       "Open the file with utf-8-sig encoding when writing.",
       "import csv\nwith open('out.csv', 'w', newline='', encoding='utf-8-sig') as f:\n    csv.writer(f).writerows(rows)"),
      ("Read it back",
       "utf-8-sig on the reading side too.",
       "with open('out.csv', encoding='utf-8-sig') as f:\n    rows = list(csv.reader(f))")],
     ["csv garbled excel", "csv utf8 bom", "excel csv encoding mojibake",
      "csv chinese characters garbled", "python csv utf8 excel"]),
]

FAQ = [
    ("Is docxbatch free?",
     "The five core commands — merge, split, replace, text, csv — are free and MIT licensed. Three advanced commands — mailmerge, xlsxmerge, normalize — are Pro, a one-time 0.005 BNB/ETH purchase. No subscription, no account."),
    ("Does it touch the network?",
     "Only --activate, which does a single chain lookup to verify your payment. Every other command is fully local."),
    ("How is Pro activation verified?",
     "It calls eth_getTransactionByHash on public RPC nodes and checks three things: the recipient matches the tool's address, the value meets the minimum, and the receipt status is success. All three must pass before it writes ~/.docxbatch/license.json. If any check fails it says exactly why and writes nothing."),
    ("Where is the license stored?",
     "~/.docxbatch/license.json — on Windows, %USERPROFILE%\\.docxbatch\\license.json. Re-activate after reinstalling the OS."),
    ("Does it handle legacy .doc?",
     "No. python-docx reads OOXML only. Convert .doc to .docx with LibreOffice or Word first."),
    ("Will it destroy my originals?",
     "Only replace and normalize without -o overwrite in place. Everything else writes to a new location. Run with -o first and check the results."),
    ("Is it slow on hundreds of files?",
     "No. Each file is opened, processed and released one at a time, so memory stays flat."),
    ("Can it run on a Linux server?",
     "Yes. Pure Python, no GUI dependency."),
]


def render(slug, title, h1, lead, problem, steps, keywords):
    nav = "".join(f'<a href="{p[0]}.html">{html.escape(p[2].split(" from ")[0].split(" by ")[0][:28])}</a>'
                  for p in PAGES[:6])
    steps_html = "".join(
        f"<h2>{html.escape(s)}</h2>\n<p>{html.escape(d)}</p>\n<pre><code>{html.escape(c)}</code></pre>\n"
        for s, d, c in steps)
    kw = "".join(f"<li>{html.escape(k)}</li>" for k in keywords)
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="description" content="{html.escape(lead)}">
<meta name="keywords" content="{html.escape(','.join(keywords))}">
<link rel="canonical" href="{BASE}/{slug}.html">
<link rel="alternate" hreflang="zh-CN" href="https://fwqfwqe.github.io/docxbatch/">
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
<nav><a href="../">← docxbatch home</a>{nav}</nav>
<h1>{html.escape(h1)}</h1>
<p class="lead">{html.escape(lead)}</p>
<p>{html.escape(problem)}</p>
{steps_html}
<div class="cta"><a class="btn" href="{REPO}">Get docxbatch — free &amp; open source</a></div>
<h2>Pro commands</h2>
<p>mailmerge, xlsxmerge and normalize are a one-time purchase. No subscription, no account:</p>
<div class="addr">{PAY}</div>
<div class="addr">{BTC}</div>
<p>After paying, run <code>docxbatch --activate &lt;tx-hash&gt;</code>. The tool verifies the transaction on-chain.</p>
<h2>Related searches</h2>
<ul>{kw}</ul>
<footer><a href="../">docxbatch home</a> · <a href="{REPO}">Source on GitHub</a> · MIT License</footer>
</div>
</body>
</html>
"""


def render_faq():
    items = "".join(f"<h2>{html.escape(q)}</h2>\n<p>{html.escape(a)}</p>\n" for q, a in FAQ)
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>docxbatch FAQ — Free Commands, Pro Activation, Compatibility</title>
<meta name="description" content="docxbatch FAQ: which commands are free, how Pro activation works, whether it touches the network, .doc support, and file safety.">
<link rel="canonical" href="{BASE}/faq.html">
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
<nav><a href="../">← docxbatch home</a></nav>
<h1>Frequently asked questions</h1>
<p class="lead">Free tier, Pro activation, compatibility, and file safety.</p>
{items}
<div class="cta"><a class="btn" href="{REPO}">Get docxbatch</a></div>
<footer><a href="../">docxbatch home</a> · <a href="{REPO}">Source on GitHub</a> · MIT License</footer>
</div>
</body>
</html>
"""


def render_index():
    cards = "".join(
        f'<li><a href="{p[0]}.html">{html.escape(p[2])}</a> — {html.escape(p[3])}</li>'
        for p in PAGES)
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>docxbatch — Batch Process Word and Excel Files from the Command Line</title>
<meta name="description" content="A single-file cross-platform CLI for batch processing .docx and .xlsx: merge, split by heading, find/replace across runs, extract text, export CSV, mail merge.">
<link rel="canonical" href="{BASE}/">
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
<h1>docxbatch</h1>
<p class="lead">Batch-process Word and Excel files from the command line. One script, no build step, cross-platform.</p>
<pre><code>docxbatch merge   a.docx b.docx -o all.docx
docxbatch split   big.docx -o outdir
docxbatch replace ./docs --find "Acme" --to "Globex" -o outdir
docxbatch text    a.docx -o a.txt
docxbatch csv     book.xlsx -o outdir</code></pre>
<div class="cta"><a class="btn" href="{REPO}">Get docxbatch — MIT, free</a></div>
<h2>Free commands</h2>
<table>
<tr><th>Command</th><th>What it does</th></tr>
<tr><td><code>merge</code></td><td>Concatenate .docx files, inserting page breaks</td></tr>
<tr><td><code>split</code></td><td>Split a long document by Heading 1</td></tr>
<tr><td><code>replace</code></td><td>Find/replace across body, tables, headers, footers — works across split runs</td></tr>
<tr><td><code>text</code></td><td>Extract plain text including tables and headers/footers</td></tr>
<tr><td><code>csv</code></td><td>Export every worksheet to UTF-8-BOM CSV</td></tr>
</table>
<h2>Pro commands</h2>
<table>
<tr><th>Command</th><th>What it does</th></tr>
<tr><td><code>mailmerge</code></td><td>Fill a Word template with Excel rows, one document per row</td></tr>
<tr><td><code>xlsxmerge</code></td><td>Merge every worksheet of many .xlsx into one workbook</td></tr>
<tr><td><code>normalize</code></td><td>Batch-set font, size and line spacing</td></tr>
</table>
<p>One-time 0.005 BNB / ETH. No subscription, no account. Verified on-chain by <code>--activate</code>.</p>
<h2>Install</h2>
<pre><code>pip install python-docx openpyxl
# or, for a global docxbatch command:
pip install git+https://github.com/fwqfwqe/docxbatch.git</code></pre>
<h2>Guides</h2>
<ul>{cards}</ul>
<p><a href="faq.html">FAQ</a></p>
<footer><a href="../">中文版</a> · <a href="{REPO}">Source on GitHub</a> · MIT License</footer>
</div>
</body>
</html>
"""


def main():
    written = []
    for slug, title, h1, lead, problem, steps, keywords in PAGES:
        (DOCS / f"{slug}.html").write_text(
            render(slug, title, h1, lead, problem, steps, keywords), encoding="utf-8")
        written.append(slug)
    (DOCS / "faq.html").write_text(render_faq(), encoding="utf-8")
    (DOCS / "index.html").write_text(render_index(), encoding="utf-8")
    written += ["faq", "index"]

    urls = [f"{BASE}/"] + [f"{BASE}/{s}.html" for s in written]
    sm = ['<?xml version="1.0" encoding="UTF-8"?>',
          '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']
    for u in urls:
        sm.append(f"<url><loc>{u}</loc><changefreq>weekly</changefreq>"
                  f"<priority>0.8</priority></url>")
    sm.append("</urlset>")
    (DOCS / "sitemap.xml").write_text("\n".join(sm), encoding="utf-8")

    print(json.dumps({"pages": len(written), "slugs": written,
                      "sitemap_urls": len(urls)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
