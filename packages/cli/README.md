# @openthesis/cli

Turn Markdown or JSON into a submission-ready Word document: a university thesis,
a journal article, or a Chinese official document (公文, GB/T 9704-2012), with the
fonts, margins, running heads, page numbers, tables and equations the format asks for.

把 Markdown 或 JSON 生成可直接提交的 Word 文档：学位论文、期刊论文、党政机关公文（GB/T 9704-2012）。

Requires Node.js 22 or newer. 需要 Node.js 22 及以上。

## Quick start · 快速开始

```bash
# Start from a Markdown starter, then build it — no template needed
npx @openthesis/cli init --type official --format md   # → official-content.md
npx @openthesis/cli build official-content.md -o 通知.docx

npx @openthesis/cli init --type thesis --format md     # 学位论文
npx @openthesis/cli build thesis-content.md -o 论文.docx
```

Install it once to get the `thesis` and `openthesis` commands:

```bash
npm install -g @openthesis/cli
thesis build 论文.md -o 论文.docx
```

## Your own format · 用自己学校、期刊或机关的格式

```bash
thesis parse 学校模板.docx --type thesis --org "XX大学"   # → 学校模板.template.json
thesis build 论文.md -t 学校模板.template.json -o 论文.docx
```

`parse` reads a `.docx` template or a text-based `.pdf` format guide (a scanned PDF
is OCR'd when OCRmyPDF is installed).

## Commands · 命令

| Command | What it does |
| --- | --- |
| `thesis init --type <t> [--format md]` | Write a starter document (`thesis`, `journal`, `official`) |
| `thesis build <content.md\|json> [-t <template.json\|name>] [-o out.docx]` | Render the document |
| `thesis parse <template.docx\|pdf> --type <t> --org <name>` | Turn a template into reusable template JSON |
| `thesis import <content.md> [-o content.json]` | Convert Markdown to the structured JSON |
| `thesis templates` | List the built-in templates |
| `thesis doctor` | Check Node.js, the required fonts, pandoc and OCR |

Built-in templates, picked by document type when `-t` is omitted:

| Name | Type | Layout |
| --- | --- | --- |
| `ustb` | thesis | 北京科技大学研究生学位论文 |
| `journal` | journal | A4, 25 mm margins, single column |
| `gbt9704` | official | GB/T 9704-2012: 156 × 225 mm text block, 22 lines, `— 1 —` page numbers |

The 公文 title uses 方正小标宋简体, which Windows and Office do not include; run
`thesis doctor` to see which fonts are missing. 公文标题用的方正小标宋简体需要自行安装。

Documentation, the Markdown contract and the source:
<https://github.com/Gluxggg/OpenThesis>

MIT License
