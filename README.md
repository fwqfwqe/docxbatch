# docxbatch

批量处理 Word / Excel 的命令行工具。单文件、零配置、跨平台。
一个脚本解决办公室最烦的重复劳动：合并、拆分、批量替换、提取文本、表格导出、套打。

```bash
python docxbatch.py merge  a.docx b.docx -o all.docx
python docxbatch.py split  big.docx -o outdir
python docxbatch.py replace ./docs --find "甲方" --to "乙方" -o outdir
python docxbatch.py text   a.docx
python docxbatch.py csv    book.xlsx -o outdir
```

## 安装

```bash
pip install python-docx openpyxl
python docxbatch.py --status
```

或者直接从 GitHub 装成全局命令（带 `docxbatch` 入口）：

```bash
pip install git+https://github.com/fwqfwqe/docxbatch.git
docxbatch --status
```

Python 3.8+。Windows / macOS / Linux 通用。
英文文档见 [README.en.md](README.en.md)。

## 免费命令

| 命令 | 作用 |
|---|---|
| `merge` | 合并多个 docx，自动插入分页符 |
| `split` | 按一级标题拆分成多个 docx |
| `replace` | 批量查找替换，覆盖正文 / 表格 / 页眉页脚，跨格式片段也能替换 |
| `text` | 提取全文纯文本（含表格与页眉页脚） |
| `csv` | xlsx 每个工作表导出为 UTF-8-BOM CSV（Excel 直接打开不乱码） |

所有命令都支持**直接传目录**，自动递归处理里面所有文件。

## Pro 命令

| 命令 | 作用 |
|---|---|
| `mailmerge` | 用 Excel 数据表套打 Word 模板（`{{字段}}` 占位），一次生成成百上千份 |
| `xlsxmerge` | 把多个 xlsx 的所有工作表合并进一个新文件 |
| `normalize` | 批量统一字体 / 字号 / 行距，救回格式混乱的文档 |

## 激活 Pro

Pro 一次性买断，无订阅，无账号，无联网验证（激活时除外）。
付款后把交易哈希交给工具，工具直接查链上记录验证，通过即写本地授权文件。

**价格**：0.005 BNB / ETH（EVM 通用，BSC / Ethereum 主网均可）

| 链 | 收款地址 |
|---|---|
| EVM（ETH / BSC） | `0x4e517b847fb80986e656e32527eebc5fb73daf6b` |
| BTC | `bc1q7uwx84uf474j8qfg7p77k6jpxyh05a5jng6vqy` |

付款后执行：

```bash
python docxbatch.py --activate 0x<你的交易哈希>
```

工具会向公共节点查询该交易：核对收款地址、金额、确认状态，全部通过才写授权。
不通过会明确告诉你原因。授权文件在 `~/.docxbatch/license.json`，重装系统后重新激活即可。

BTC 付款请把交易哈希发到 issue，我会人工确认后签发授权。

## 常见问题

**Q：replace 换了目录后原文件会丢吗？**
不会。带 `-o` 时输出到新目录，原文件不动；不带 `-o` 才原地覆盖。

**Q：为什么用 csv 而不是直接给 xlsx？**
CSV 无格式、体积小、可 diff、可直接喂给数据库或脚本。导出用 UTF-8-BOM，Excel 双击不乱码。

**Q：会联网吗？**
只有 `--activate` 会联网（查链上交易）。其余命令纯本地，不发任何请求。

## License

MIT，见 [LICENSE](LICENSE)。
