# docxbatch (English)

Batch-process Word and Excel files from the command line. One script, no build step, cross-platform.

```bash
docxbatch merge   a.docx b.docx -o all.docx
docxbatch split   big.docx -o outdir
docxbatch replace ./docs --find "Acme" --to "Globex" -o outdir
docxbatch text    a.docx -o a.txt
docxbatch csv     book.xlsx -o outdir
```

[中文文档](README.md) · [Docs site](https://fwqfwqe.github.io/docxbatch/) · [Releases](https://github.com/fwqfwqe/docxbatch/releases)

## Install

```bash
pip install python-docx openpyxl
```

Or install the CLI entry point straight from GitHub:

```bash
pip install git+https://github.com/fwqfwqe/docxbatch.git
docxbatch --status
```

Python 3.8+. Windows / macOS / Linux.

## Free commands

| Command | What it does |
|---|---|
| `merge` | Concatenate multiple `.docx`, inserting page breaks |
| `split` | Split a long document by Heading 1 into separate files |
| `replace` | Find/replace across body, tables, headers and footers — works even when the phrase is split across formatting runs |
| `text` | Extract plain text including tables and headers/footers |
| `csv` | Export every worksheet to UTF-8-BOM CSV (opens in Excel without mojibake) |

Every command accepts a **directory** and recurses into it.

## Pro commands

| Command | What it does |
|---|---|
| `mailmerge` | Fill a Word template with `{{field}}` placeholders from an Excel sheet, one document per row |
| `xlsxmerge` | Merge every worksheet of many `.xlsx` files into one workbook |
| `normalize` | Batch-set font / size / line spacing across a folder |

## Activating Pro

One-time purchase, no subscription, no account, no phone-home (except the single chain lookup at activation).

**Price: 0.005 BNB / ETH** (EVM — BSC or Ethereum mainnet)

| Chain | Address |
|---|---|
| EVM (ETH / BSC) | `0x4e517b847fb80986e656e32527eebc5fb73daf6b` |
| BTC | `bc1q7uwx84uf474j8qfg7p77k6jpxyh05a5jng6vqy` |

After paying, run:

```bash
docxbatch --activate 0x<your transaction hash>
```

The tool queries public RPC nodes for `eth_getTransactionByHash` and verifies the recipient address, the amount and the receipt status. All three must pass before it writes `~/.docxbatch/license.json`. If any check fails it tells you exactly why and writes nothing.

## FAQ

**Does it touch the network?** Only `--activate` does. Every other command is fully local.

**Does it support legacy `.doc`?** No — `python-docx` reads OOXML only. Convert `.doc` to `.docx` with LibreOffice or Word first.

**Will it overwrite my originals?** Only `replace` and `normalize` without `-o` overwrite in place. Pass `-o <dir>` to write to a new folder and keep originals.

**Why UTF-8-BOM for CSV?** Plain UTF-8 CSV opens as mojibake in Excel on Windows. The BOM makes Excel detect UTF-8 while `utf-8-sig` readers still parse it fine.

## License

MIT — see [LICENSE](LICENSE).
