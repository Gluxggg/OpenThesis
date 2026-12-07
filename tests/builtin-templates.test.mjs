// Built-in templates: what a build gets when the author supplies no template.
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { spawnSync } from 'node:child_process';
import JSZip from 'jszip';
import {
  BUILTIN_TEMPLATES,
  createUSTBTemplate,
  defaultTemplateName,
  getBuiltinTemplate,
} from '../packages/docx-renderer/dist/index.js';

const cli = resolve('packages/cli/dist/index.js');

function run(args, cwd) {
  return spawnSync(process.execPath, [cli, ...args], { cwd, encoding: 'utf8' });
}

/** Millimetres to twips, rounded the way the presets round. */
const mm = value => Math.round((value * 1440) / 25.4);

async function documentXml(path) {
  const zip = await JSZip.loadAsync(readFileSync(path));
  return zip.file('word/document.xml').async('string');
}

test('the USTB template ships inside the renderer package, not the repository root', () => {
  // An installed package has no repository `assets/` directory. When the asset
  // was read from there, every npm install silently fell back to one section.
  const manifest = JSON.parse(readFileSync('packages/docx-renderer/package.json', 'utf8'));
  assert.ok(manifest.files.includes('templates'), 'package.json `files` must ship templates/');
  const template = createUSTBTemplate();
  assert.ok((template.pageSections ?? []).length > 1, 'the parsed USTB template, not the minimal fallback');
  // The minimal fallback carries a dozen styles; the parsed template carries 70+.
  assert.ok(Object.keys(template.styles).length > 50);
});

test('every document type has a built-in default, and each name resolves', () => {
  assert.equal(defaultTemplateName('thesis'), 'ustb');
  assert.equal(defaultTemplateName('journal'), 'journal');
  assert.equal(defaultTemplateName('official'), 'gbt9704');
  assert.equal(defaultTemplateName(undefined), 'ustb');
  for (const entry of BUILTIN_TEMPLATES) {
    const template = getBuiltinTemplate(entry.name);
    assert.ok(template, entry.name);
    assert.equal(template.meta.documentType, entry.documentType);
  }
  assert.equal(getBuiltinTemplate('GBT9704')?.meta.documentType, 'official');
  assert.equal(getBuiltinTemplate('nope'), undefined);
});

test('the GB/T 9704 preset has the standard 156 × 225 mm text block', () => {
  const { page } = getBuiltinTemplate('gbt9704');
  assert.equal(page.width, mm(210));
  assert.equal(page.height, mm(297));
  assert.equal(page.margins.top, mm(37));
  assert.equal(page.margins.left, mm(28));
  // Within one twip: each margin is rounded to whole twips on its own.
  assert.ok(Math.abs(page.width - page.margins.left - page.margins.right - mm(156)) <= 1);
  assert.ok(Math.abs(page.height - page.margins.top - page.margins.bottom - mm(225)) <= 1);
  assert.equal(page.gutter, undefined);
  assert.equal(page.mirrorMargins, undefined);
});

test('an official document built without -t gets the GB/T 9704 page, not the thesis page', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-builtin-'));
  assert.equal(run(['init', '--type', 'official', '--format', 'md'], dir).status, 0);
  const result = run(['build', 'official-content.md', '-o', 'out.docx'], dir);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /built-in template "gbt9704"/);

  const xml = await documentXml(join(dir, 'out.docx'));
  const pgMar = xml.match(/<w:pgMar [^>]*\/>/)[0];
  assert.match(pgMar, new RegExp(`w:top="${mm(37)}"`));
  assert.match(pgMar, new RegExp(`w:bottom="${mm(35)}"`));
  assert.match(pgMar, new RegExp(`w:left="${mm(28)}"`));
  assert.match(pgMar, new RegExp(`w:right="${mm(26)}"`));
  assert.match(pgMar, /w:gutter="0"/);
  assert.match(xml, /<w:docGrid [^>]*w:linePitch="579"/);
});

test('-t accepts a built-in name, and an unknown name lists the choices', () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-builtin-'));
  assert.equal(run(['init', '--type', 'journal', '--format', 'md'], dir).status, 0);

  const named = run(['build', 'journal-content.md', '-t', 'journal', '-o', 'a.docx'], dir);
  assert.equal(named.status, 0, named.stderr);
  assert.match(named.stdout, /built-in template "journal"/);

  const mismatched = run(['build', 'journal-content.md', '-t', 'gbt9704', '-o', 'b.docx'], dir);
  assert.equal(mismatched.status, 0, mismatched.stderr);
  assert.match(mismatched.stderr, /is a official template; the content is journal/);

  const unknown = run(['build', 'journal-content.md', '-t', 'no-such-template', '-o', 'c.docx'], dir);
  assert.equal(unknown.status, 1);
  assert.match(unknown.stderr, /Template not found/);
  assert.match(unknown.stderr, /ustb, journal, gbt9704/);
});

test('a local file named like a built-in still wins over the built-in', () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-builtin-'));
  assert.equal(run(['init', '--type', 'thesis', '--format', 'md'], dir).status, 0);
  writeFileSync(join(dir, 'ustb'), JSON.stringify(getBuiltinTemplate('journal')));
  const result = run(['build', 'thesis-content.md', '-t', 'ustb', '-o', 'out.docx'], dir);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, new RegExp(`Template: .*ustb`));
  assert.doesNotMatch(result.stdout, /built-in template/);
});

test('every Markdown starter builds as written', () => {
  for (const type of ['thesis', 'journal', 'official']) {
    const dir = mkdtempSync(join(tmpdir(), 'openthesis-starter-'));
    const init = run(['init', '--type', type, '--format', 'md'], dir);
    assert.equal(init.status, 0, init.stderr);
    const build = run(['build', `${type}-content.md`, '-o', 'out.docx'], dir);
    assert.equal(build.status, 0, build.stderr);
    assert.match(build.stdout, new RegExp(`${type} built successfully`));
    assert.doesNotMatch(build.stderr, /Image not found|Warning/i);
  }
});

test('init refuses an unknown --format', () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-starter-'));
  const result = run(['init', '--format', 'docx'], dir);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /Invalid --format/);
});

test('a missing image is reported on stderr, not only as a placeholder in the document', () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-image-'));
  writeFileSync(join(dir, 'paper.md'), '# Title\n\n## 第一章\n\n![图题](figures/missing.png)\n');
  const result = run(['build', 'paper.md', '-o', 'out.docx'], dir);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stderr, /Image not found: .*missing\.png/);
});

test('templates lists every built-in and marks the defaults', () => {
  const result = run(['templates'], process.cwd());
  assert.equal(result.status, 0, result.stderr);
  for (const entry of BUILTIN_TEMPLATES) assert.match(result.stdout, new RegExp(entry.name));
  assert.equal((result.stdout.match(/\(default\)/g) ?? []).length, 3);
});

test('an official document numbers its pages the GB/T 9704 way', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'openthesis-builtin-'));
  assert.equal(run(['init', '--type', 'official', '--format', 'md'], dir).status, 0);
  const result = run(['build', 'official-content.md', '-o', 'out.docx'], dir);
  assert.equal(result.status, 0, result.stderr);

  const zip = await JSZip.loadAsync(readFileSync(join(dir, 'out.docx')));
  const xml = await zip.file('word/document.xml').async('string');
  const rels = await zip.file('word/_rels/document.xml.rels').async('string');
  const settings = await zip.file('word/settings.xml').async('string');
  const footerPart = type => {
    const id = xml.match(new RegExp(`<w:footerReference [^>]*w:type="${type}"[^>]*r:id="([^"]+)"|<w:footerReference [^>]*r:id="([^"]+)"[^>]*w:type="${type}"`));
    assert.ok(id, `a ${type} footer reference`);
    const target = rels.match(new RegExp(`Id="${id[1] ?? id[2]}"[^>]*Target="([^"]+)"`))[1];
    return zip.file(`word/${target}`).async('string');
  };

  // 单页码居右空一字, 双页码居左空一字, 4号 宋体 between 一字线.
  const odd = await footerPart('default');
  const even = await footerPart('even');
  assert.match(odd, /<w:jc w:val="right"\/>/);
  assert.match(even, /<w:jc w:val="left"\/>/);
  for (const part of [odd, even]) {
    assert.match(part, /— <\/w:t>/);
    assert.match(part, /> —<\/w:t>/);
    assert.match(part, /PAGE/);
    assert.match(part, /<w:sz w:val="28"\/>/);
    assert.match(part, /w:eastAsia="宋体"/);
  }
  assert.match(settings, /<w:evenAndOddHeaders(?! w:val="false")/);
});

test('doctor reports Node.js and every font the built-in formats name', () => {
  const result = run(['doctor'], process.cwd());
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /Node\.js/);
  for (const font of ['宋体', '黑体', '仿宋', '楷体', 'Times New Roman', '方正小标宋简体']) {
    // Listed either as found or as missing, or the platform could not list fonts at all.
    assert.ok(result.stdout.includes(font) || /could not list installed fonts/.test(result.stdout), font);
  }
  assert.match(result.stdout, /pandoc/);
  assert.match(result.stdout, /OCR/);
});

test('the CLI installs as both `thesis` and `openthesis`', () => {
  const manifest = JSON.parse(readFileSync('packages/cli/package.json', 'utf8'));
  assert.equal(manifest.bin.thesis, './dist/index.js');
  assert.equal(manifest.bin.openthesis, './dist/index.js');
});
