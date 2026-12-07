<p align="center">
  <img src="assets/logo.png" alt="OpenThesis logo" width="180" />
</p>

<h1 align="center">OpenThesis</h1>

<p align="center">
  <strong>AI-powered Document Template Engine</strong>
</p>

<p align="center">
  <a href="README.md"><img src="https://img.shields.io/badge/Language-English-2563eb" alt="English"></a>
  <a href="README.zh-CN.md"><img src="https://img.shields.io/badge/语言-简体中文-dc2626" alt="简体中文"></a>
</p>

<p align="center">
  <a href="https://github.com/Gluxggg/OpenThesis/actions/workflows/ci.yml"><img src="https://github.com/Gluxggg/OpenThesis/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/status-V2_complete-brightgreen" alt="Status">
  <img src="https://img.shields.io/badge/node-%3E%3D22-success" alt="Node">
  <img src="https://img.shields.io/badge/pnpm-11.x-orange" alt="pnpm">
</p>

---

**One engine, infinite templates.** Parse `.docx` templates or infer reusable styles from text-based `.pdf` references. Write in Markdown or structured JSON. Export submission-ready DOCX.

For **university theses**, **journal articles**, and **government official documents** — with correct fonts, margins, headers, page numbers, table formatting, and equation rendering.

---

<p align="center">
  <img src="assets/how-it-works.png" alt="How OpenThesis works: a DOCX or text-based PDF template reference and Markdown or JSON content feed the parser packages, and the DOCX renderer produces a submission-ready .docx" width="100%" />
</p>

---

## Why?

| Existing tools                          | OpenThesis                                                              |
| --------------------------------------- | ----------------------------------------------------------------------- |
| Template **filling** (docxtemplater)    | Template **understanding** — knows what a heading, abstract, or 发文字号 IS |
| One template format hardcoded           | Parse `.docx` or infer text-PDF layouts → JSON style DSL                 |
| Formatting parameters scattered in code | All formatting driven by the parsed template                            |
| Markdown → LaTeX (pandoc/ThesisForge)   | Markdown or structured JSON → editable **DOCX**                         |
| Single document type                    | **Thesis + Journal + 公文** — one engine, three domains                   |

## PDF template support

Many universities, journals, and government agencies publish their formatting guides or sample documents only as PDF. OpenThesis can now parse a **text-based PDF** and infer the reusable OpenThesis template that drives DOCX output.

| Input | Current support | Notes |
| --- | --- | --- |
| `.docx` template | ✅ Native | Extracts named styles, inheritance, page geometry, headers, footers, and columns |
| Text-based `.pdf` | ✅ Heuristic inference | Infers page size, margins, columns, fonts, sizes, weights, alignment, line spacing, semantic roles, the running heads and page number, and the table rules |
| Scanned `.pdf` | ✅ With OCRmyPDF | `parse` runs OCRmyPDF locally when the PDF has no text layer; without it the error says what to install |
| Markdown / OpenThesis JSON | ✅ Native | Used as document content and rendered to editable DOCX |

```bash
node packages/cli/dist/index.js parse format-guide.pdf \
  --type thesis --org "XX University"
# → format-guide.template.json
```

PDF stores positioned glyphs instead of named Word styles. OpenThesis groups text into lines, reads each font's PostScript name off the page's font objects (`SimSun`, `SimHei`, `TimesNewRomanPS-BoldMT`) and maps it to the family the writing guide names — 宋体, 黑体, 楷体, 仿宋 — keeping the bold and italic the face itself declares. It measures the text column rather than the running head or a paragraph's first-line indent, and treats a numbered line as a heading only when it is set larger than the body, so a table of contents does not turn into a chapter. The drawn rules are read too, after the page transform: a three-line table or a full grid becomes `tableFormat`, with the outer rules, the thinner header rule as its own border, and a shaded header band. The generated JSON still carries warnings, because inference cannot recover information the file does not encode — including, when a PDF draws several different tables, which one was kept.

Review the generated template before production use. Drawing objects, footnotes and scanned pages without a text layer remain outside this PDF slice; the running heads, footer page number and table rules are read out of the page bands and paths. A scanned PDF is OCR'd with a locally installed OCRmyPDF, or with whatever `OPENTHESIS_OCR_COMMAND` names, otherwise `parse` tells you what to install.

## Quick Start

The fastest way needs only Node.js 22+, no clone:

```bash
npx @openthesis/cli init --type thesis --format md     # → thesis-content.md
npx @openthesis/cli build thesis-content.md -o 论文.docx
npm install -g @openthesis/cli                         # optional: the `thesis` and `openthesis` commands
```

To work from the repository instead, you also need pnpm (`corepack enable` provides the pinned version).

```bash
# 1. Install — `pnpm install` also builds every package
git clone https://github.com/Gluxggg/OpenThesis.git
cd OpenThesis
pnpm install

# 2. Build the included Markdown example directly
pnpm cli build examples/sample-thesis.md -o output.docx

# 3. Start your own document from a Markdown starter — no template needed
pnpm cli init --type official --format md      # → official-content.md
pnpm cli build official-content.md -o 通知.docx  # GB/T 9704 layout, built in

# 4. Use your own school's, journal's or agency's format
pnpm cli parse 你的学校模板.docx --type thesis --org "XX大学"
pnpm cli parse 期刊格式说明.pdf --type journal --org "Journal Name"
pnpm cli build 你的论文.md -t 你的学校模板.template.json -o output.docx
```

`pnpm cli …` runs from the repository root, so give it paths relative to the
root (or absolute ones). `node packages/cli/dist/index.js …` is the same command
and works from any directory.

### Built-in templates

`build` without `-t` picks the built-in template for the content's type, and
`-t <name>` selects one explicitly. `thesis templates` lists them.

| Name      | Type       | Layout                                                                 |
| --------- | ---------- | ---------------------------------------------------------------------- |
| `ustb`    | `thesis`   | 北京科技大学研究生学位论文 — cover, front matter and body sections       |
| `journal` | `journal`  | Neutral A4 manuscript, 25 mm margins, single column                     |
| `gbt9704` | `official` | GB/T 9704-2012 — A4, 156 × 225 mm text block, 22 lines at 28.95 pt, `— 1 —` page numbers right on odd pages and left on even |

The built-ins are starting points. A university, journal or agency with its own
rules should be parsed from its template with `thesis parse`.

### Fonts

Output names the fonts the formats require; Word substitutes any that are not
installed. Chinese Windows ships 宋体, 黑体, 仿宋, 楷体 and Times New Roman. The 公文 title
and 发文机关标志 use 方正小标宋简体, which is not bundled with Windows or Office:
install it, or Word falls back to another face. `thesis doctor` lists which of these fonts are installed, along with Node.js and the optional pandoc and OCRmyPDF.

Markdown can also be exported as inspectable JSON:

```bash
pnpm cli import manuscript.md --type thesis -o manuscript.json
```

## Agent Skill

OpenThesis ships as a standard repository skill at `.codex/skills/openthesis`. Agents can invoke it explicitly with `$openthesis`, or discover it automatically for thesis, journal, official-document, Word/PDF-template, and Markdown-to-DOCX tasks.

The skill includes a stable wrapper, focused workflow references, the Markdown contract, the content-schema quick reference, and UI metadata:

```bash
node .codex/skills/openthesis/scripts/openthesis.mjs build manuscript.md \
  --type thesis -t university.template.json -o final.docx
```

## Three Document Types, One Engine

| `--type`   | Use Case           | Key Features                                                                       |
| ---------- | ------------------ | ---------------------------------------------------------------------------------- |
| `thesis`   | 学士/硕士/博士论文         | Structured cover, nested chapters, figures, tables, equations, references |
| `journal`  | 学术期刊投稿             | Authors, affiliations, abstract, keywords, nested sections, references    |
| `official` | 党政机关公文 (GB/T 9704) | Red header, 发文字号, 主送/抄送、附件和落款                                  |

### 公文示例 (Official Document)

```json
{
  "type": "official",
  "meta": {
    "title": "关于做好2026年防汛工作的通知",
    "issuingAuthority": "XX省人民政府",
    "documentNumber": "X政发〔2026〕1号",
    "documentCategory": "通知",
    "primaryRecipients": ["各市、州人民政府"],
    "date": "2026年6月13日"
  },
  "body": [
    { "type": "paragraph", "text": "为切实做好2026年防汛工作……" }
  ]
}
```

## Packages

| Package                       | npm | Description                                                |
| ----------------------------- | --- | ---------------------------------------------------------- |
| `@openthesis/document-schema` | [npm](https://www.npmjs.com/package/@openthesis/document-schema)   | Domain models for thesis, journal, official documents      |
| `@openthesis/markdown-parser` | [npm](https://www.npmjs.com/package/@openthesis/markdown-parser)   | Markdown + front matter → typed document JSON              |
| `@openthesis/template-parser` | [npm](https://www.npmjs.com/package/@openthesis/template-parser)   | Parse DOCX or infer text-PDF layout → JSON style DSL       |
| `@openthesis/docx-renderer`   | [npm](https://www.npmjs.com/package/@openthesis/docx-renderer)   | Template-driven DOCX renderer (dolanmiu/docx)              |
| `@openthesis/equation-engine` | [npm](https://www.npmjs.com/package/@openthesis/equation-engine)   | LaTeX math AST + Unicode/Pandoc compatibility fallbacks    |
| `@openthesis/cli`             | [npm](https://www.npmjs.com/package/@openthesis/cli) | CLI (`thesis` or `openthesis`): `parse`, `import`, `init`, `build`, `templates`, `doctor` |

## Features

- ✅ **Style inheritance resolution** — DOCX `basedOn` chains are recursively resolved
- ✅ **Text-based PDF templates** — Font faces, weights, the text column, running heads and table rules are inferred into the same reusable style DSL, not just sizes (heuristic; see the PDF scope note above)
- ✅ **Template-silent vs. explicit formatting** — A style declares only what the template actually specifies; the renderer fills the rest from domain defaults (学位论文 vs. GB/T 9704 公文), so a formatting-free template still produces correct headings
- ✅ **Semantic role detection** — Heuristically maps style names → block types (e.g. "标题 1" → heading1), restricted to paragraph styles and anchored so `Table Grid` is not mistaken for a heading
- ✅ **Page geometry extraction** — Margins, page size, columns from every section, including paragraph-level section breaks
- ✅ **Template diagnostics** — `parse` reports a template that carries no formatting, inherits from undefined styles, or declares more sections than can be rendered
- ✅ **Content validation** — `build` checks content against the schema and reports every problem at once with a path
- ✅ **Template-fitted tables** — Width follows the printable page area; cell, header, and caption typography resolve through the template
- ✅ **Chinese + Western font separation** — 中文宋体/黑体 + English Times New Roman
- ✅ **Header/footer/page numbers** — With template-configurable text
- ✅ **Image embedding** — PNG/JPEG/GIF/BMP detection, aspect ratio, and captions
- ✅ **Real Word lists** — Auto-numbered bullets and numbering via OOXML, with each list restarting its own counter
- ✅ **Lists, code blocks, and blockquotes** — Native paragraph rendering with borders and indents
- ✅ **Markdown import** — Front matter (scalars, flow sequences, block sequences), nested sections, lists, tables, figures, code, quotes, and display equations
- ✅ **Inline formatting** — `**bold**`, `*italic*`, `` `code` ``, `~~strikethrough~~` and `[links](url)` become real Word runs and hyperlink relationships instead of being flattened to plain text; nested emphasis and table-cell formatting are kept too
- ✅ **Markdown footnotes** — `[^1]` references and their definitions become real Word footnotes, numbered by Word
- ✅ **Scanned PDFs** — `parse` runs a locally installed OCRmyPDF when a PDF has no text layer
- ✅ **Direct Markdown builds** — `.md` → `.docx` without an intermediate file
- ✅ **Agent-ready Skill** — Standard `SKILL.md`, executable wrapper, UI metadata, and progressive references
- ✅ **Native Office Math core** — Fractions, roots, scripts, sums, integrals, symbols, and Greek letters emit OMML
- ✅ **Advanced native math slice** — Functions, limits, accents, scalable delimiters, binomials, matrices, cases, and aligned equations
- ✅ **Statistical symbol formatting** — Statistics and population parameters recognised in body text and tables (t, F, p, P, M, SD, r, df, χ², μ, σ…) are set in Times New Roman italic, never bold; vector/matrix symbols are set bold italic
- ✅ **Conversion diagnostics** — `convertLatexToOmml` reports whether the result is native OMML or a lossy Unicode fallback, and why
- ✅ **Legacy format support** — Backward compatible with existing `{cover_blocks, body_blocks}` JSON
- 🚧 **Remaining V3 coverage** — User-defined macros, array column specifications, equation arrays, and less common AMS environments

## Tech Stack

- **TypeScript** — strict mode, ESM
- **pnpm workspace** — monorepo
- **dolanmiu/docx** — DOCX generation
- **JSZip** + **fast-xml-parser** — DOCX template parsing
- **PDF.js** — Text and layout extraction from PDF references
- **Node.js ≥ 22**

## How Template Parsing Works

A `.docx` file is a ZIP archive containing XML files. The key ones:

```
word/styles.xml      → Style definitions (fonts, sizes, spacing, alignment)
word/document.xml    → Page geometry (margins, size, columns)
```

The template parser:

1. **Unzips** the `.docx` with JSZip
2. **Parses** `styles.xml` to extract every paragraph and character style
3. **Resolves inheritance** — if "Heading 1" is `basedOn="Normal"`, all Normal's properties are merged in
4. **Extracts page settings** from `document.xml` section properties
5. **Detects semantic roles** — regex matching on style names + outline level fallback
6. **Outputs** a clean JSON DSL

This is the **key differentiator** vs docxtemplater/dolanmiu-docx: those tools fill templates with data, but OpenThesis **understands** the template's formatting logic.

For a text-based PDF, the parser uses PDF.js to extract page geometry and positioned text, groups text items into lines, clusters fonts and sizes into reusable styles, estimates margins/columns/spacing, and assigns semantic roles. It emits the same template DSL consumed by the existing DOCX renderer.

## Roadmap

| Phase | Goal                                            | Status     |
| ----- | ----------------------------------------------- | ---------- |
| V1    | Core engine: parse + render + CLI               | ✅ Done     |
| V2    | Images + double-column output; Markdown parser  | ✅ Done     |
| V3    | Native LaTeX → OMML insertion                   | 🚧 In progress (core + advanced common subset) |


## Star History
<a href="https://www.star-history.com/?repos=Gluxggg%2FOpenThesis&type=date&legend=bottom-right">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=Gluxggg/OpenThesis&type=date&theme=dark&legend=bottom-right&sealed_token=Ox0FRvFHuhL8XFkGZbRaltIW5xOjjr_FINCudPFW-xjxqtcdJ_C4uhwl7uJoBnKHDbgp2CjIUf5jm4NNLaWDtkbfOaGxInn4g7cNbI3HFUn4PikQgcg6gNugDaR_ZXiO3V_WSljteiv1MAkRynoTldkIJGZ_kPEZhw3CNRjnc9F0rF3HBlOM3p-dviJ_" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=Gluxggg/OpenThesis&type=date&legend=bottom-right&sealed_token=Ox0FRvFHuhL8XFkGZbRaltIW5xOjjr_FINCudPFW-xjxqtcdJ_C4uhwl7uJoBnKHDbgp2CjIUf5jm4NNLaWDtkbfOaGxInn4g7cNbI3HFUn4PikQgcg6gNugDaR_ZXiO3V_WSljteiv1MAkRynoTldkIJGZ_kPEZhw3CNRjnc9F0rF3HBlOM3p-dviJ_" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=Gluxggg/OpenThesis&type=date&legend=bottom-right&sealed_token=Ox0FRvFHuhL8XFkGZbRaltIW5xOjjr_FINCudPFW-xjxqtcdJ_C4uhwl7uJoBnKHDbgp2CjIUf5jm4NNLaWDtkbfOaGxInn4g7cNbI3HFUn4PikQgcg6gNugDaR_ZXiO3V_WSljteiv1MAkRynoTldkIJGZ_kPEZhw3CNRjnc9F0rF3HBlOM3p-dviJ_" />
 </picture>
</a>

## Contributing

Contributions are welcome! Please open an issue to report bugs or propose new features. For code changes, submit a focused pull request with a clear description and relevant tests.

Before submitting a pull request, run:

```bash
pnpm check
pnpm audit --prod
```

## Development checks

```bash
pnpm check          # strict TypeScript build + automated tests
pnpm smoke:pack     # install the packed packages outside the repo and build with them
pnpm audit --prod   # production dependency security audit
```

## License

MIT © 2026 OpenThesis
