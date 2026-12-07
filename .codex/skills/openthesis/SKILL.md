---
name: openthesis
description: "Convert academic manuscripts and Chinese official documents between Markdown or structured OpenThesis JSON and submission-ready DOCX, parse DOCX templates, and infer reusable style JSON from text-based PDF references. Use for thesis, journal, 公文, Markdown-to-DOCX, Word/PDF template parsing, document rendering, format validation, or troubleshooting OpenThesis CLI workflows."
---

# OpenThesis

Use the repository's typed pipeline instead of constructing Word files ad hoc:

`DOCX/text-PDF template → template JSON` and `Markdown/JSON content + template JSON → DOCX`.

## Choose the workflow

- For Markdown input, read [references/markdown.md](references/markdown.md), then use direct build unless the user also needs editable JSON.
- For structured JSON, read [references/schema.md](references/schema.md) only when creating or repairing content blocks.
- For a custom `.docx` or text-based `.pdf` template reference, parse it first and then render with the resulting `.template.json`.
- **For a journal submission — a publisher's Word template, an author guide, or "format my paper for journal X" — read [references/journal-submission.md](references/journal-submission.md) first.** It explains the two kinds of journal template, what the generator does on its own, and what still needs a person.
- For setup, exact commands, validation, and failure recovery, read [references/workflows.md](references/workflows.md).

## Execute

1. Locate the OpenThesis repository root. Prefer the current checkout; otherwise honor `OPENTHESIS_ROOT` when it points to a checkout. With neither (the skill copied on its own), the wrapper runs the published `@openthesis/cli` through `npx`, which needs only Node.js 22+ and network access the first time.
2. Check that Node.js is at least 22 and that `packages/cli/dist/index.js` exists. If it does not, install with the frozen lockfile and build once.
3. Run `node .codex/skills/openthesis/scripts/openthesis.mjs <command> ...` from any directory inside the checkout. The subcommand is bare (`build`, `parse`, `import`, `init`); the `thesis build …` spelling in the README is the installed `thesis` bin and is also accepted.
4. Keep source files unchanged. Always use a distinct output path and resolve image paths relative to the Markdown or JSON content file. `build` refuses a path that resolves to the input or the template.
5. Use a user-provided parsed template whenever available. If none is supplied, `build` picks the built-in template for the content type (`ustb` for a thesis, `journal`, or `gbt9704` for 公文; `thesis templates` lists them). State which one was used, and do not claim institution-specific compliance from `ustb` or `journal`. Relay any `Template: …` warnings `parse` or `build` prints.
6. After modifying the engine or skill, run `pnpm check` and the Skill Creator validator before handing off. The validator's path differs per platform; do not hardcode it.

## Guardrails

- Do not invent university, publisher, or GB/T formatting rules that are absent from the parsed template.
- Treat PDF-derived styles as heuristic. Report parser warnings, review the generated JSON, and request OCR when the PDF has no extractable text.
- Do not silently discard unsupported Markdown; preserve it as plain paragraph text when possible and report material limitations. A parsed template's `warnings` array lists what the engine could not represent — pass it on.
- Treat generated DOCX files as outputs, not source-of-truth content.
- For equations, describe the supported core subset as native OMML and disclose that advanced macros or environments may fall back or render literally.
