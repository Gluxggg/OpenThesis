#!/usr/bin/env node
// ============================================================
// @openthesis/cli — OpenThesis Command Line Interface
// ============================================================
// Usage:
//   thesis parse <template.docx|pdf> [--type thesis|journal|official] [--org <name>] [--force]
//   thesis import <content.md> [--type thesis|journal|official] [-o <content.json>] [--force]
//   thesis build <content.json|content.md> [-t <template.json>] [-o <output.docx>] [--force]
//   thesis init [--type thesis|journal|official] [--format json|md] [--force]
//   thesis templates
//   thesis doctor
//   `-t` takes a template .json or a built-in name (ustb, journal, gbt9704).
//   `--force`/`-y` are accepted by every command that writes a file.
// ============================================================

import { readFileSync, writeFileSync, realpathSync, mkdirSync, existsSync, mkdtempSync, rmSync } from 'fs';
import { resolve, dirname, extname, basename, join } from 'path';
import { tmpdir } from 'os';
import { spawnSync } from 'child_process';
import { parsePdfTemplate, parseTemplate } from '@openthesis/template-parser';
import { parseMarkdown } from '@openthesis/markdown-parser';
import { renderLegacy, renderDocument, getBuiltinTemplate, defaultTemplateName, BUILTIN_TEMPLATES } from '@openthesis/docx-renderer';
import { validateDocument, validateLegacyDocument, formatIssues } from '@openthesis/document-schema';
import type { DocumentTemplate, DocumentType, LegacyDocumentJSON, ThesisDocument, JournalArticle, OfficialDocument } from '@openthesis/document-schema';

// The help text and CLAUDE.md document `thesis build …` (the bin is named
// `thesis`), while the agent skill invokes the CLI directly as `build …`.
// Both spellings are accepted so the documented form actually works.
/** Read from the package manifest so `--version` cannot drift from the release. */
const VERSION = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf-8')).version as string;

const rawArgs = process.argv.slice(2);
const args = rawArgs[0] === 'thesis' ? rawArgs.slice(1) : rawArgs;
const command = args[0];

async function main() {
  // Help and version are global options, so they are honoured wherever they
  // appear: `thesis build --help` used to treat `--help` as a file name.
  // Every other flag belongs to a command and is checked against that
  // command's table in rejectUnknownFlags.
  if (args.includes('--help') || args.includes('-h')) { printHelp(); return; }
  if (args.includes('--version') || args.includes('-v')) { console.log(VERSION); return; }

  switch (command) {
    case 'parse':   await cmdParse(args.slice(1)); break;
    case 'import':  cmdImport(args.slice(1)); break;
    case 'build':   await cmdBuild(args.slice(1)); break;
    case 'init':    cmdInit(args.slice(1)); break;
    case 'templates': cmdTemplates(args.slice(1)); break;
    case 'doctor':  cmdDoctor(args.slice(1)); break;
    case undefined: printHelp(); break;
    default:
      console.error(`Unknown command: ${command}`);
      printHelp();
      process.exit(1);
  }
}

// ── thesis import <content.md> ────────────────────────────

function cmdImport(args: string[]) {
  rejectUnknownFlags(command, args);
  if (args.length < 1) {
    console.error('Usage: thesis import <content.md> [--type thesis|journal|official] [-o <content.json>]');
    process.exit(1);
  }

  const fromStdin = args[0] === '-';
  const inputPath = fromStdin ? '-' : resolve(args[0]);
  if (!fromStdin && !isMarkdownPath(inputPath)) {
    console.error('Markdown input must use a .md or .markdown extension.');
    process.exit(1);
  }
  const typeOption = readOption(args, '--type');
  const outputOption = readOption(args, '-o');
  if (fromStdin && !outputOption) {
    console.error('Reading Markdown from stdin requires -o <content.json>.');
    process.exit(1);
  }
  const outputPath = outputOption
    ? resolve(outputOption)
    : inputPath.slice(0, -extname(inputPath).length) + '.json';

  if (isSamePath(outputPath, inputPath)) {
    console.error('Output path must be different from the Markdown input path.');
    process.exit(1);
  }
  ensureOverwritable(outputPath, args);
  ensureOutputDir(outputPath);

  try {
    const document = parseMarkdown(readTextFile(inputPath), {
      documentType: typeOption ? validateDocType(typeOption) : undefined,
      sourceName: basename(inputPath, extname(inputPath)),
    });
    writeFileSync(outputPath, JSON.stringify(document, null, 2) + '\n', 'utf-8');
    console.log('✅ Markdown imported successfully!');
    console.log(`   Type:   ${document.type}`);
    console.log(`   Output: ${outputPath}`);
  } catch (err: unknown) {
    console.error(`\n❌ Failed to import Markdown: ${errorMessage(err)}`);
    process.exit(1);
  }
}

// ── thesis parse <template.docx|pdf> ──────────────────────

async function cmdParse(args: string[]) {
  rejectUnknownFlags(command, args);
  if (args.length < 1) {
    console.error('Usage: thesis parse <template.docx|pdf> [--type thesis|journal|official] [--org <name>]');
    process.exit(1);
  }

  const templatePath = resolve(args[0]);
  const templateExtension = extname(templatePath).toLowerCase();
  if (!['.docx', '.pdf'].includes(templateExtension)) {
    console.error('Template input must be a .docx or .pdf file.');
    process.exit(1);
  }
  const docType = validateDocType(readOption(args, '--type') ?? 'thesis');
  const orgName = readOption(args, '--org');

  console.log(`Parsing template: ${templatePath}`);
  console.log(`Document type:   ${docType}`);

  try {
    const buffer = readFileSync(templatePath);
    const metadata = {
      organization: orgName,
      documentType: docType,
      sourceFile: templatePath,
    };
    let template: DocumentTemplate;
    if (templateExtension === '.pdf') {
      try {
        template = await parsePdfTemplate(buffer, metadata);
      } catch (error: unknown) {
        // A scanned PDF has no text layer. When the machine has OCRmyPDF, give
        // it a turn instead of refusing outright.
        if (!isScannedPdf(error)) throw error;
        template = await parsePdfViaOcr(templatePath, metadata);
      }
    } else {
      template = await parseTemplate(buffer, metadata);
    }

    const outPath = templatePath.slice(0, -extname(templatePath).length) + '.template.json';
    ensureOverwritable(outPath, args);
    ensureOutputDir(outPath);
    writeFileSync(outPath, JSON.stringify(template, null, 2), 'utf-8');

    console.log(`\n✅ Template parsed successfully!`);
    console.log(`   Output:    ${outPath}`);
    console.log(`   Org:       ${template.meta.organization}`);
    console.log(`   Type:      ${template.meta.documentType}`);
    console.log(`   Page:      ${Math.round(template.page.width / 20)}pt × ${Math.round(template.page.height / 20)}pt`);
    if (template.page.columns && template.page.columns > 1) {
      console.log(`   Columns:   ${template.page.columns}`);
    }
    console.log(`   Styles:    ${Object.keys(template.styles).length} found, ${Object.keys(template.styleRoles).length} roles detected`);
    for (const warning of template.meta.warnings ?? []) console.log(`   Warning:   ${warning}`);
    console.log(`\n   Style roles:`);
    for (const [styleId, role] of Object.entries(template.styleRoles)) {
      const style = template.styles[styleId];
      // A style only declares the properties its template actually specifies,
      // so every field here is optional.
      const fontInfo = style
        ? [
            style.font.eastAsia || style.font.name || '(default font)',
            style.font.size ? `${style.font.size / 2}pt` : '(default size)',
          ].join(' ')
        : '—';
      console.log(`     ${styleId} → ${role} (${fontInfo})`);
    }

    if (template.warnings && template.warnings.length > 0) {
      console.log(`\n   ⚠️  ${template.warnings.length} warning${template.warnings.length === 1 ? '' : 's'}:`);
      for (const warning of template.warnings) {
        console.log(`     - ${warning}`);
      }
    }
  } catch (err: unknown) {
    console.error(`\n❌ Failed to parse template: ${errorMessage(err)}`);
    process.exit(1);
  }
}
async function cmdBuild(args: string[]) {
  rejectUnknownFlags(command, args);
  if (args.length < 1) {
    console.error('Usage: thesis build <content.json|content.md> [-t <template.json>] [-o <output.docx>] [--type thesis|journal|official]');
    process.exit(1);
  }

  const fromStdin = args[0] === '-';
  const contentPath = fromStdin ? '-' : resolve(args[0]);
  const templateOption = readOption(args, '-t');
  const outputOption = readOption(args, '-o');
  const typeOption = readOption(args, '--type');
  // `-t gbt9704` names a built-in template; anything else is a file. A file
  // that happens to share a built-in's name wins, so an existing `-t ustb`
  // pointing at a local file keeps working.
  const builtinName = templateOption && !existsSync(templateOption) && getBuiltinTemplate(templateOption)
    ? templateOption.toLowerCase()
    : undefined;
  if (templateOption && !builtinName && !existsSync(templateOption)) {
    console.error(`Template not found: ${resolve(templateOption)}`);
    console.error(`  Pass a template .json from \`thesis parse\`, or a built-in name: ${BUILTIN_TEMPLATES.map(entry => entry.name).join(', ')}`);
    process.exit(1);
  }
  const templatePath = templateOption && !builtinName ? resolve(templateOption) : null;
  const toStdout = outputOption !== undefined && isStdout(outputOption);
  const outputPath = outputOption
    ? (toStdout ? '-' : resolve(outputOption))
    : ['.json', '.md', '.markdown'].includes(extname(contentPath).toLowerCase())
      ? contentPath.slice(0, -extname(contentPath).length) + '.docx'
      : contentPath + '.docx';

  if (toStdout) {
    // The document is binary: one progress line on stdout would corrupt it, so
    // everything this command prints moves to stderr.
    console.log = (...parts: unknown[]) => console.error(...parts);
    if (process.stdout.isTTY) {
      console.error('Refusing to write a binary DOCX to a terminal.');
      console.error('  Redirect it (`-o - > out.docx`) or pass a file path.');
      process.exit(1);
    }
  }
  if (!toStdout && isSamePath(outputPath, contentPath)) {
    console.error('Output path must be different from the content input path.');
    process.exit(1);
  }
  if (!toStdout && templatePath && isSamePath(outputPath, templatePath)) {
    console.error('Output path must be different from the template path.');
    process.exit(1);
  }
  if (!toStdout) {
    ensureOverwritable(outputPath, args);
    ensureOutputDir(outputPath);
  }

  console.log(`Content:  ${contentPath}`);
  console.log(`Template: ${templatePath || `(built-in${builtinName ? ` ${builtinName}` : ', chosen by document type'})`}`);
  console.log(`Output:   ${outputPath}`);

  try {
    const source = readTextFile(contentPath);
    // stdin carries no extension, so a leading `{` is the only honest signal.
    const isMarkdown = fromStdin ? !source.trimStart().startsWith('{') : isMarkdownPath(contentPath);
    const contentJson = isMarkdown
      ? parseMarkdown(source, {
          documentType: typeOption ? validateDocType(typeOption) : undefined,
          sourceName: basename(contentPath, extname(contentPath)),
        })
      : JSON.parse(source);
    const contentDir = dirname(contentPath);

    let template: DocumentTemplate;
    if (templatePath) {
      template = JSON.parse(readTextFile(templatePath));
      // A parsed template carries the problems found while parsing it.
      if (template.warnings && template.warnings.length > 0) {
        for (const warning of template.warnings) {
          console.warn(`  ⚠️  Template: ${warning}`);
        }
      }
    } else {
      // A named built-in, or the one that matches the document's type: a 公文
      // used to be laid out on the USTB thesis page whenever `-t` was omitted.
      const contentType = contentJson && typeof contentJson === 'object' && 'type' in contentJson
        ? (contentJson.type as DocumentType)
        : undefined;
      const name = builtinName ?? defaultTemplateName(contentType);
      const info = BUILTIN_TEMPLATES.find(entry => entry.name === name)!;
      console.log(`  Using built-in template "${info.name}": ${info.description}`);
      if (contentType && info.documentType !== contentType) {
        console.warn(`  ⚠️  Template "${info.name}" is a ${info.documentType} template; the content is ${contentType}.`);
      }
      template = getBuiltinTemplate(name)!;
    }

    if (isMarkdown) console.log(`  Markdown imported as: ${contentJson.type}`);
    if (contentJson && typeof contentJson === 'object' && 'type' in contentJson) {
      console.log(`  Structured document detected: ${contentJson.type}`);

      // Validate before rendering: the renderer's own checks are few, and the
      // errors it can raise name neither the offending block nor its path.
      const issues = validateDocument(contentJson);
      if (issues.length > 0) {
        console.error(`\n❌ Invalid document content — ${issues.length} problem${issues.length === 1 ? '' : 's'}:`);
        console.error(formatIssues(issues));
        process.exit(1);
      }

      const buffer = await renderDocument({
        outputPath: toStdout ? '' : outputPath,
        template,
        document: contentJson,
        contentDir,
        pageNumberRestart: !args.includes('--no-page-restart'),
      });
      if (toStdout) process.stdout.write(buffer);
    } else {
      console.log('  Legacy document format detected, falling back to renderLegacy...');

      const legacyIssues = validateLegacyDocument(contentJson);
      if (legacyIssues.length > 0) {
        console.error(`\n❌ Invalid document content — ${legacyIssues.length} problem${legacyIssues.length === 1 ? '' : 's'}:`);
        console.error(formatIssues(legacyIssues));
        process.exit(1);
      }

      const buffer = await renderLegacy(contentJson as LegacyDocumentJSON, template, toStdout ? '' : outputPath, contentDir);
      if (toStdout) process.stdout.write(buffer);
    }

    // The type is the one the content declares. Legacy JSON has no `type`
    // field, so it reports itself as a plain document rather than keeping the
    // old guess that read the title for 期刊/公文/通知.
    console.log(`\n✅ ${contentJson.type ?? 'document'} built successfully!`);
    console.log(`   Output: ${outputPath}`);
  } catch (err: unknown) {
    console.error(`\n❌ Failed to build: ${errorMessage(err)}`);
    process.exit(1);
  }
}

// ── thesis templates ──────────────────────────────────────

function cmdTemplates(args: string[]) {
  rejectUnknownFlags(command, args);
  console.log('Built-in templates (use with `thesis build <content> -t <name>`):\n');
  for (const entry of BUILTIN_TEMPLATES) {
    const isDefault = defaultTemplateName(entry.documentType) === entry.name;
    console.log(`  ${entry.name.padEnd(9)} ${entry.documentType.padEnd(9)} ${entry.description}${isDefault ? '  (default)' : ''}`);
  }
  console.log('\nWithout -t, build picks the default for the content\'s type.');
  console.log('For a school, journal or agency of your own: thesis parse <its-template.docx|pdf>');
}

// ── thesis doctor ─────────────────────────────────────────

/**
 * The faces the built-in formats name, and the names a system may list them by.
 *
 * The document only *names* a font; Word substitutes any that is missing
 * without saying so, which is how a 公文 title ends up in the wrong face and
 * nobody can tell why. The aliases cover the Chinese name, the English family
 * name Windows registers, and the GB2312 variants agencies install.
 */
const REQUIRED_FONTS: { name: string; aliases: string[]; usedBy: string; bundled: string }[] = [
  { name: '宋体', aliases: ['宋体', 'SimSun'], usedBy: 'thesis, journal, 公文页码', bundled: 'Chinese Windows' },
  { name: '黑体', aliases: ['黑体', 'SimHei'], usedBy: 'thesis, journal, official headings', bundled: 'Chinese Windows' },
  { name: '仿宋', aliases: ['仿宋', 'FangSong', '仿宋_GB2312', 'FangSong_GB2312'], usedBy: 'official body', bundled: 'Chinese Windows' },
  { name: '楷体', aliases: ['楷体', 'KaiTi', '楷体_GB2312', 'KaiTi_GB2312'], usedBy: 'official headings', bundled: 'Chinese Windows' },
  { name: 'Times New Roman', aliases: ['Times New Roman'], usedBy: 'all Western text', bundled: 'Windows, macOS' },
  { name: '方正小标宋简体', aliases: ['方正小标宋简体', 'FZXiaoBiaoSong-B05S', '方正小标宋_GBK', 'FZXiaoBiaoSong-B05'], usedBy: 'official title and 发文机关标志', bundled: 'not bundled with Windows or Office' },
];

function cmdDoctor(args: string[]) {
  rejectUnknownFlags(command, args);
  let failed = false;
  const line = (status: 'ok' | 'warn' | 'fail', label: string, detail: string) => {
    const mark = status === 'ok' ? '✅' : status === 'warn' ? '⚠️ ' : '❌';
    // A CJK character takes two terminal columns, so padEnd alone misaligns them.
    const width = [...label].reduce((sum, ch) => sum + (/[\u3000-\u9fff\uff00-\uffef]/.test(ch) ? 2 : 1), 0);
    console.log(`  ${mark} ${label}${' '.repeat(Math.max(1, 18 - width))} ${detail}`);
  };

  console.log('OpenThesis doctor\n');
  const nodeMajor = Number(process.versions.node.split('.')[0]);
  if (nodeMajor >= 22) line('ok', 'Node.js', process.versions.node);
  else { failed = true; line('fail', 'Node.js', `${process.versions.node} — OpenThesis needs 22 or newer`); }
  line('ok', 'OpenThesis', VERSION);

  const fonts = installedFontFamilies();
  if (!fonts) {
    line('warn', 'Fonts', 'could not list installed fonts (no font registry or fc-list); check them in Word');
  } else {
    for (const font of REQUIRED_FONTS) {
      const found = font.aliases.some(alias => fonts.has(alias.toLowerCase()));
      if (found) line('ok', font.name, font.usedBy);
      else line('warn', font.name, `missing — used by ${font.usedBy}; Word will substitute another face (${font.bundled})`);
    }
  }

  // pandoc is an .exe on Windows, so it resolves without a shell — the same way
  // the equation engine calls it.
  const pandoc = spawnSync('pandoc', ['--version'], { encoding: 'utf-8' });
  if (pandoc.status === 0) line('ok', 'pandoc', `${pandoc.stdout.split(/\r?\n/)[0]} (optional: equation fallback)`);
  else line('warn', 'pandoc', 'not found (optional: only used for LaTeX the native equation engine does not cover)');

  if (hasOcrTool()) line('ok', 'OCR', `${ocrCommand()} (optional: scanned PDF templates)`);
  else line('warn', 'OCR', `${ocrCommand()} not found (optional: only needed to parse a scanned PDF template)`);

  console.log(failed ? '\nFix the ❌ items above before building.' : '\nReady. ⚠️ items only affect the features named on their line.');
  if (failed) process.exit(1);
}

/**
 * Lower-cased family names of the installed fonts, or `undefined` when the
 * platform offers no way to list them.
 *
 * Windows registers each face under `…\Windows NT\CurrentVersion\Fonts` as
 * `SimSun & NSimSun (TrueType)`; PowerShell reads both the machine and the
 * per-user key and prints UTF-8, which `reg.exe`'s OEM code page does not.
 * Elsewhere fontconfig's `fc-list` names every family, Chinese names included.
 */
function installedFontFamilies(): Set<string> | undefined {
  const names = new Set<string>();
  const add = (raw: string) => {
    for (const part of raw.split(/\s*[&,]\s*/)) {
      const name = part.replace(/\s*\((TrueType|OpenType|Type 1|VGA res)\)\s*$/i, '').trim();
      if (name) names.add(name.toLowerCase());
    }
  };

  if (process.platform === 'win32') {
    const script = [
      '[Console]::OutputEncoding = [Text.Encoding]::UTF8',
      "foreach ($key in 'HKLM:\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts','HKCU:\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts') {",
      '  if (Test-Path $key) { (Get-Item $key).GetValueNames() }',
      '}',
    ].join('\n');
    const result = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], { encoding: 'utf-8' });
    if (result.status !== 0 || !result.stdout) return undefined;
    for (const entry of result.stdout.split(/\r?\n/)) add(entry);
    return names;
  }

  const result = spawnSync('fc-list', [':', 'family'], { encoding: 'utf-8' });
  if (result.status !== 0 || !result.stdout) return undefined;
  for (const entry of result.stdout.split(/\r?\n/)) add(entry);
  return names;
}

// ── thesis init [--type thesis|journal|official] ───────────

function cmdInit(args: string[]) {
  rejectUnknownFlags(command, args);
  // Shared with every other command so `init --type=journal` works too; the
  // old `args.indexOf('--type')` lookup silently produced a thesis sample.
  const docType = validateDocType(readOption(args, '--type') ?? 'thesis');
  const format = readOption(args, '--format') ?? 'json';
  if (format !== 'json' && format !== 'md') {
    console.error(`Invalid --format: "${format}". Use json or md.`);
    process.exit(1);
  }
  if (format === 'md') {
    // Markdown is the format most authors write in, so it gets a starter too.
    const file = `${docType}-content.md`;
    ensureOverwritable(file, args);
    writeFileSync(file, MARKDOWN_STARTERS[docType], 'utf-8');
    console.log(`✅ Created ${file}`);
    console.log('   Next steps:');
    console.log(`     1. Write your content in ${file}`);
    console.log(`     2. thesis build ${file} -o ${docType}.docx`);
    console.log(`        (built-in "${defaultTemplateName(docType)}" layout; add -t <template.json> for your own)`);
    return;
  }
  // Overwriting a sample the author has since edited would cost them their work.
  ensureOverwritable(`${docType}-content.json`, args);

  switch (docType) {
    case 'thesis':   createThesisSample(); break;
    case 'journal':  createJournalSample(); break;
    case 'official': createOfficialSample(); break;
    default:         createThesisSample(); break;
  }
}

function createThesisSample() {
  const content: ThesisDocument = {
    type: 'thesis',
    meta: {
      title: '示例学位论文标题',
      degree: 'master',
      date: '2026年6月',
    },
    cover: [
      { type: 'spacer', lines: 6 },
      { type: 'centered_text', text: 'XX大学', font_size_pt: 26, bold: true },
      { type: 'centered_text', text: 'University Name (English)', font_size_pt: 16, bold: false },
      { type: 'spacer', lines: 2 },
      { type: 'centered_text', text: '示例硕士学位论文', font_size_pt: 22, bold: true },
      { type: 'spacer', lines: 4 },
      { type: 'centered_text', text: '学科专业：XXX', font_size_pt: 14, bold: false },
      { type: 'centered_text', text: '研究方向：XXX', font_size_pt: 14, bold: false },
      { type: 'centered_text', text: '日    期：2026年6月', font_size_pt: 14, bold: false },
      { type: 'page_break' },
    ],
    sections: [
      {
        id: 'intro',
        type: 'chapter',
        title: '第一章  绪论',
        content: [
          { type: 'heading2', text: '1.1  研究背景' },
          { type: 'paragraph', text: '正文示例——宋体小四号字，1.5倍行距，首行缩进2字符。西文使用Times New Roman。' },
          { type: 'heading2', text: '1.2  研究目的与意义' },
          { type: 'paragraph', text: '在此撰写研究目的...' },
        ],
      },
      {
        id: 'theory',
        type: 'chapter',
        title: '第二章  理论基础',
        content: [
          { type: 'heading2', text: '2.1  基本方程' },
          { type: 'paragraph', text: '控制方程为：' },
          { type: 'equation', latex: 'E = mc^2' },
        ],
      },
      {
        id: 'conclusion',
        type: 'chapter',
        title: '第三章  结论',
        content: [
          { type: 'paragraph', text: '研究成果总结...' },
        ],
      },
    ],
    backMatter: {
      references: [
        { id: '1', text: '作者一, 作者二. 论文标题. 期刊名称, 2026.' }
      ]
    }
  };

  writeFileSync('thesis-content.json', JSON.stringify(content, null, 2), 'utf-8');
  console.log('✅ Created thesis-content.json (学位论文示例)');
  printInitNext('thesis');
}

function createJournalSample() {
  const content: JournalArticle = {
    type: 'journal',
    meta: {
      title: '示例期刊论文标题',
      authors: [
        { name: '作者一', affiliations: [{ institution: 'XX大学' }] },
        { name: '作者二', affiliations: [{ institution: 'XX研究所' }] },
        { name: '通讯作者', isCorresponding: true, affiliations: [{ institution: 'XX大学' }] }
      ],
      abstract: '本文研究了XXX问题，采用XXX方法，得出XXX结论。',
      keywords: ['关键词一', '关键词二', '关键词三']
    },
    sections: [
      {
        id: 'intro',
        type: 'introduction',
        title: '1  Introduction',
        content: [
          { type: 'paragraph', text: 'Introduction content here. This is a sample journal article body text.' },
          { type: 'heading2', text: '1.1  Background' },
          { type: 'paragraph', text: 'Background and literature review content...' },
        ]
      },
      {
        id: 'methods',
        type: 'methods',
        title: '2  Methods',
        content: [
          { type: 'paragraph', text: 'Methodology description...' },
        ]
      },
      {
        id: 'results',
        type: 'results',
        title: '3  Results and Discussion',
        content: [
          { type: 'paragraph', text: 'Results analysis...' },
          { type: 'table', caption: 'Table 1  Experimental results', headers: ['Parameter', 'Value', 'Error'], data: [['p1', '0.123', '±0.001'], ['p2', '0.456', '±0.002']] },
        ]
      },
      {
        id: 'conclusion',
        type: 'conclusion',
        title: '4  Conclusion',
        content: [
          { type: 'paragraph', text: 'Concluding remarks...' },
        ]
      }
    ],
    backMatter: {
      references: [
        { id: '1', text: 'Author A, Author B. Title of paper. Journal Name, 2026, 100(1): 1-10.' },
        { id: '2', text: 'Author C. Title of book. Publisher, 2025.' }
      ]
    }
  };

  writeFileSync('journal-content.json', JSON.stringify(content, null, 2), 'utf-8');
  console.log('✅ Created journal-content.json (期刊论文示例)');
  printInitNext('journal');
}

function createOfficialSample() {
  const content: OfficialDocument = {
    type: 'official',
    meta: {
      title: '关于做好2026年防汛工作的通知',
      issuingAuthority: 'XX省人民政府',
      documentNumber: 'X政发〔2026〕1号',
      documentCategory: '通知',
      primaryRecipients: ['各市、州人民政府', '省政府各部门'],
      ccRecipients: ['省委各部门', '省人大常委会办公厅', '省政协办公厅'],
      date: '2026年6月13日',
    },
    body: [
      { type: 'recipient_line', text: '各市、州人民政府，省政府各部门：', recipientType: 'primary' },
      { type: 'paragraph', text: '为切实做好2026年防汛工作，保障人民群众生命财产安全，现将有关事项通知如下：' },
      { type: 'heading1', text: '一、提高思想认识，压实防汛责任' },
      { type: 'paragraph', text: '各级各部门要充分认识当前防汛形势的严峻性，坚决克服麻痹思想和侥幸心理。要严格落实以行政首长负责制为核心的各项防汛责任制，确保责任到人、措施到位。' },
      { type: 'heading1', text: '二、加强监测预警，做好应急准备' },
      { type: 'paragraph', text: '气象、水文部门要加强监测预报，及时发布预警信息。各地要修订完善防汛应急预案，充实抢险救援队伍，储备充足的防汛物资。' },
    ],
    attachments: [
      {
        order: 1,
        title: '2026年防汛重点区域清单',
        content: [
          { type: 'paragraph', text: '1. XX水库周边区域' },
          { type: 'paragraph', text: '2. XX河流中下游低洼地带' }
        ]
      }
    ]
  };

  writeFileSync('official-content.json', JSON.stringify(content, null, 2), 'utf-8');
  console.log('✅ Created official-content.json (公文示例)');
  printInitNext('official');
}

function printInitNext(type: DocumentType) {
  console.log('   Next steps:');
  console.log(`     1. Edit the generated JSON with your content`);
  console.log(`     2. thesis build ${type}-content.json -o ${type}.docx   (built-in "${defaultTemplateName(type)}" layout)`);
  console.log(`     3. For your own format: thesis parse <your-template.docx> --type ${type}`);
  console.log(`        then thesis build ${type}-content.json -t <your-template.template.json>`);
}

/** What `init --format md` writes: a manuscript that builds as it stands. */
const MARKDOWN_STARTERS: Record<DocumentType, string> = {
  thesis: `---
type: thesis
title: 论文题目
titleEn: Thesis Title in English
author: 姓名
supervisor: 导师姓名
department: 学院名称
major: 专业名称
degree: master
date: 2026年6月
keywords: [关键词一, 关键词二, 关键词三]
abstract: 在此撰写中文摘要。
---

# 论文题目

## 第一章 绪论

### 1.1 研究背景

正文从这里开始。**加粗**、*斜体* 和脚注[^1]都会成为真正的 Word 格式。

### 1.2 研究内容

- 第一项研究内容
- 第二项研究内容

## 第二章 理论基础

控制方程为：

$$
E = mc^2
$$

| 参数 | 取值 | 单位 |
| --- | --- | --- |
| 长度 | 1.0 | m |

插图写法（把图片放在本文件旁边的 figures 目录）：

<!-- ![图题](figures/example.png) -->

## 第三章 结论

研究成果总结。

[^1]: 脚注内容。
`,
  journal: `---
type: journal
title: 论文题目
authors: [作者一, 作者二]
affiliations: [XX大学 XX学院]
keywords: [关键词一, 关键词二, 关键词三]
abstract: 在此撰写摘要：研究目的、方法、结果与结论。
---

# 论文题目

## 1 引言

正文从这里开始。

## 2 方法

方法描述。

## 3 结果与讨论

| 参数 | 数值 | 误差 |
| --- | --- | --- |
| p1 | 0.123 | ±0.001 |

## 4 结论

结论。
`,
  official: `---
type: official
title: 关于做好某项工作的通知
issuingAuthority: XX市人民政府办公室
documentNumber: X政办发〔2026〕1号
documentCategory: 通知
primaryRecipients: [各区人民政府, 市政府各部门]
date: 2026年6月13日
---

# 关于做好某项工作的通知

为做好某项工作，现将有关事项通知如下：

## 一、提高思想认识

正文内容。

## 二、强化工作落实

正文内容。
`,
};

const VALID_DOC_TYPES: DocumentType[] = ['thesis', 'journal', 'official'];

/**
 * The options each command actually reads.
 *
 * This used to be one flat set shared by every command, so a flag belonging to
 * a different command was accepted and then ignored: `init --org Acme -t
 * missing.json` exited 0 and wrote a sample, and `build x.json --org Acme`
 * built the document as if `--org` had never been there. A flag outside the
 * running command's row is now an error.
 */
const COMMAND_FLAGS: Record<string, readonly string[]> = {
  parse:  ['--type', '--org'],
  import: ['--type', '-o'],
  build:  ['--type', '-t', '-o', '--no-page-restart'],
  init:   ['--type', '--format'],
  templates: [],
  doctor: [],
};

/**
 * Every command that writes a file runs the same overwrite guard, so these are
 * the only flags that are not command-specific. `--help`/`--version` are
 * global too, but main() answers them before dispatch.
 */
const OVERWRITE_FLAGS = ['--force', '-y'];

/**
 * Read an option written either as `--flag value` or `--flag=value`.
 *
 * The `=` form used to be ignored outright: `build x.md --type=official` fell
 * back to the front-matter type and exited 0, so the flag silently did nothing.
 */
function readOption(args: string[], flag: string): string | undefined {
  const inlinePrefix = `${flag}=`;
  const inline = args.find(arg => arg.startsWith(inlinePrefix));
  if (inline !== undefined) {
    const value = inline.slice(inlinePrefix.length);
    if (!value) {
      console.error(`Missing value for ${flag}.`);
      process.exit(1);
    }
    return value;
  }

  const index = args.indexOf(flag);
  if (index < 0) return undefined;
  const value = args[index + 1];
  // `-` is a value (stdin/stdout), not a stray flag.
  if (!value || (value.startsWith('-') && value !== '-')) {
    console.error(`Missing value for ${flag}.`);
    process.exit(1);
  }
  return value;
}

/**
 * Fail loudly on a flag the current command does not read.
 *
 * The table is per command: `-t` on `init` or `--org` on `build` used to be
 * accepted and silently dropped, so the command exited 0 having done something
 * other than what was asked.
 */
function rejectUnknownFlags(command: string, args: string[]): void {
  const known = [...COMMAND_FLAGS[command], ...OVERWRITE_FLAGS];
  for (const arg of args) {
    if (!arg.startsWith('-') || arg === '-') continue;
    const name = arg.includes('=') ? arg.slice(0, arg.indexOf('=')) : arg;
    if (!known.includes(name)) {
      console.error(`Unknown option: ${name}`);
      console.error(`   \`thesis ${command}\` accepts: ${known.join(', ')}`);
      process.exit(1);
    }
  }
}

/**
 * True when two paths refer to the same file.
 *
 * Windows and macOS filesystems are case-insensitive, so the previous plain
 * string comparison let `import a.md -o a.MD` overwrite the Markdown source
 * with the JSON it had just produced.
 *
 * Case folding is applied on *every* platform on purpose, not just the
 * case-insensitive ones: the same command line may later be run where `a.md` and
 * `a.MD` are one file, so refusing the pair everywhere is the rule that cannot
 * destroy a source file. `tests/cli.test.mjs` pins that behaviour.
 */
function isSamePath(a: string, b: string): boolean {
  const normalize = (p: string) => {
    const resolved = resolve(p);
    try {
      return realpathSync.native(resolved).toLowerCase();
    } catch {
      // Output paths usually do not exist yet.
      return resolved.toLowerCase();
    }
  };
  return normalize(a) === normalize(b);
}

/** Read UTF-8 text, dropping a BOM that would otherwise break JSON.parse. */
function readTextFile(path: string): string {
  // `-` means stdin, so a manuscript can be piped in without a temp file.
  if (path === '-') return readFileSync(0, 'utf-8').replace(/^\uFEFF/, '');
  return readFileSync(path, 'utf-8').replace(/^\uFEFF/, '');
}

/** Create the output's parent directory so `-o a/b/c.docx` works like `mkdir -p`. */
function ensureOutputDir(path: string): void {
  mkdirSync(dirname(resolve(path)), { recursive: true });
}

/**
 * Refuse to write over an existing file unless `--force` was given.
 *
 * Every output used to be overwritten in silence, so a second run — or a typo in
 * `-o` — destroyed the previous document without a word.
 */
function ensureOverwritable(path: string, args: string[]): void {
  if (!existsSync(path)) return;
  if (args.includes('--force') || args.includes('-y')) return;
  console.error(`Output already exists: ${path}`);
  console.error('  Pass --force to overwrite it.');
  process.exit(1);
}

/** True when the caller asked to write the document to stdout. */
function isStdout(path: string): boolean {
  return path === '-';
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/** What `parsePdfTemplate` throws when the PDF carries no text layer. */
function isScannedPdf(error: unknown): boolean {
  return /run OCR first/i.test(errorMessage(error));
}

const OCR_HINT = 'Install OCRmyPDF (pip install ocrmypdf), or set OPENTHESIS_OCR_COMMAND to an OCR CLI that accepts "--skip-text --output-type pdf <input> <output>".';

/**
 * The OCR program to run.
 *
 * OCRmyPDF is the default, and `OPENTHESIS_OCR_COMMAND` points at any command
 * that writes a text-layer PDF with the same arguments — so the CLI is not tied
 * to one installer and a bundled tesseract.js is not required for scanned input.
 */
function ocrCommand(): string {
  const override = process.env.OPENTHESIS_OCR_COMMAND?.trim();
  return override || 'ocrmypdf';
}

type PdfTemplateMeta = NonNullable<Parameters<typeof parsePdfTemplate>[1]>;

/**
 * OCR a scanned PDF with the local `ocrmypdf`, then parse the text layer it
 * adds.
 *
 * The tool is looked up through the shell on Windows, where it is a `.cmd`; a
 * missing tool is a clear message rather than a stack trace, and a failing run
 * reports what it printed. The OCR copy lives in a temp directory and is
 * removed either way.
 */
async function parsePdfViaOcr(filePath: string, metadata: PdfTemplateMeta): Promise<DocumentTemplate> {
  if (!hasOcrTool()) {
    throw new Error(`No text layer was found (the PDF looks scanned). ${OCR_HINT}`);
  }
  console.log(`   No text layer found; running local OCR with ${ocrCommand()}...`);
  const workDir = mkdtempSync(join(tmpdir(), 'openthesis-ocr-'));
  const ocrPath = join(workDir, 'ocr.pdf');
  try {
    const result = runOcrCommand(['--skip-text', '--output-type', 'pdf', filePath, ocrPath]);
    if (result.status !== 0 || !existsSync(ocrPath)) {
      const detail = String(result.stderr ?? result.stdout ?? '').trim();
      throw new Error(`OCR failed${detail ? `: ${detail}` : ''}. ${OCR_HINT}`);
    }
    return await parsePdfTemplate(readFileSync(ocrPath), metadata);
  } finally {
    rmSync(workDir, { recursive: true, force: true });
  }
}

function hasOcrTool(): boolean {
  return runOcrCommand(['--version']).status === 0;
}

/** Run the OCR command, resolving it through the shell on Windows (`.cmd`). */
function runOcrCommand(ocrArgs: string[]): ReturnType<typeof spawnSync> {
  const command = ocrCommand();
  if (process.platform === 'win32') {
    const line = [command, ...ocrArgs].map(quoteShellArg).join(' ');
    return spawnSync(line, { shell: true, encoding: 'utf-8' });
  }
  return spawnSync(command, ocrArgs, { encoding: 'utf-8' });
}

function quoteShellArg(value: string): string {
  return /[\s"]/.test(value) ? `"${value.replace(/"/g, '\\"')}"` : value;
}

function isMarkdownPath(path: string): boolean {
  return ['.md', '.markdown'].includes(extname(path).toLowerCase());
}

function validateDocType(value: string | undefined): DocumentType {
  if (!value || !VALID_DOC_TYPES.includes(value as DocumentType)) {
    console.error(`\n\u274c Invalid document type: "${value || ''}"`);
    console.error(`   Valid types: ${VALID_DOC_TYPES.join(', ')}`);
    process.exit(1);
  }
  return value as DocumentType;
}

// ── Help ──────────────────────────────────────────────────

function printHelp() {
  console.log(`
  OpenThesis — AI-powered Document Template Engine
  ─────────────────────────────────────────────────

  Parse .docx or text-based .pdf templates. Write in structured JSON.
  Output submission-ready DOCX. For thesis, journal
  articles, and official documents (公文).

  Commands:
    thesis parse <template.docx|pdf> Parse template → JSON style DSL
    thesis import <content.md>        Convert Markdown → structured JSON
    thesis build <content.json|md>    Render document → .docx
    thesis init [--type <t>]          Create sample content file
    thesis templates                  List the built-in templates
    thesis doctor                     Check Node.js, required fonts, pandoc and OCR

  Document types (--type):
    thesis   — 学位论文 (default)
    journal  — 期刊论文
    official — 公文 (GB/T 9704)

  Built-in templates (-t <name>; without -t, build picks one by type):
    ustb     — 学位论文 (北京科技大学)       default for thesis
    journal  — 通用期刊稿件 (A4, 25 mm)     default for journal
    gbt9704  — GB/T 9704-2012 党政机关公文   default for official

  Examples:
    thesis parse 清华博士模板.docx --type thesis --org "清华大学"
    thesis parse 学位论文格式.pdf --type thesis --org "XX大学"
    thesis parse elsevier-template.docx --type journal
    thesis parse 公文模板.docx --type official --org "XX省人民政府"

    thesis init --type official --format md
    thesis build official-content.md -o 通知.docx

    thesis import manuscript.md --type thesis
    thesis build manuscript.md -t template.json -o output.docx
    thesis build thesis-content.json -t template.json -o output.docx

  Global options (accepted by every command):
    --force, -y           Overwrite an existing output file
    --help, -h            Show this help
    --version, -v         Print the version
    -                     Read the input from stdin (build, import)

  Options by command — a flag outside its row is an error:
    parse <template.docx>    --type <t>  --org <name>   (a scanned PDF is OCR'd with ocrmypdf when installed)
    import <content.md>      --type <t>  -o <content.json>    (stdin input requires -o)
    build <content.json|md>  --type <t>  -t <template.json|name> (default: built-in for the type)
                             --no-page-restart          Continue page numbers across the
                                                        whole document; needed only for viewers
                                                        that drop tables otherwise (LibreOffice)
                             -o <output.docx>                 (default: input + .docx, "-" for stdout)
    init                     --type <t>  --format json|md     (default: json)

  parse, import, build and init all refuse to replace an existing output
  unless --force/-y is given, so none of them can destroy work in silence.

  Examples:
    thesis import - --type journal -o paper.json < manuscript.md
    thesis build - -t template.json -o - > output.docx
  `);
}

main().catch(e => { console.error(e); process.exit(1); });
