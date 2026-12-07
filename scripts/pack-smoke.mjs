#!/usr/bin/env node
// Install the packed packages outside the repository and build a document.
//
// The repository tests run against `packages/*/dist` inside the checkout, where
// a file read from the repository root still resolves. An installed package
// has no repository around it: the built-in USTB template used to be read from
// `<repo>/assets`, so every npm install silently rendered with the minimal
// fallback. This builds the way a user would and checks the result.

import { execSync, spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync, copyFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '..');
const packages = ['document-schema', 'equation-engine', 'markdown-parser', 'template-parser', 'docx-renderer', 'cli'];
const work = mkdtempSync(join(tmpdir(), 'openthesis-pack-'));
const packs = join(work, 'packs');
const app = join(work, 'app');

function sh(command, cwd) {
  // `shell` so the `.cmd` shims of pnpm and npm resolve on Windows.
  execSync(command, { cwd, stdio: ['ignore', 'ignore', 'inherit'], shell: true });
}

function fail(message) {
  console.error(`pack smoke test failed: ${message}`);
  process.exit(1);
}

try {
  for (const name of packages) sh(`pnpm pack --pack-destination "${packs}"`, join(root, 'packages', name));
  const tarballs = readdirSync(packs).filter(file => file.endsWith('.tgz')).map(file => `"${join(packs, file)}"`);
  if (tarballs.length !== packages.length) fail(`expected ${packages.length} tarballs, found ${tarballs.length}`);

  mkdirSync(app);
  writeFileSync(join(app, 'package.json'), '{ "name": "openthesis-pack-smoke", "private": true }\n');
  sh(`npm install --no-audit --no-fund ${tarballs.join(' ')}`, app);

  const bin = join(app, 'node_modules', '@openthesis', 'cli', 'dist', 'index.js');
  copyFileSync(join(root, 'examples', 'sample-thesis.md'), join(app, 'paper.md'));
  const result = spawnSync(process.execPath, [bin, 'build', 'paper.md', '-o', 'paper.docx'], { cwd: app, encoding: 'utf8' });
  if (result.status !== 0) fail(`build exited ${result.status}\n${result.stderr}`);
  if (/built-in USTB template is missing|Could not read the built-in/.test(result.stderr)) {
    fail(`the installed renderer could not find its template\n${result.stderr}`);
  }

  const zip = await JSZip.loadAsync(readFileSync(join(app, 'paper.docx')));
  const xml = await zip.file('word/document.xml').async('string');
  const sections = (xml.match(/<w:sectPr/g) ?? []).length;
  // The parsed USTB template splits a thesis into cover / front matter / body.
  if (sections < 2) fail(`expected the multi-section USTB layout, got ${sections} section(s)`);

  const official = spawnSync(process.execPath, [bin, 'init', '--type', 'official', '--format', 'md'], { cwd: app, encoding: 'utf8' });
  if (official.status !== 0) fail(`init exited ${official.status}\n${official.stderr}`);
  const built = spawnSync(process.execPath, [bin, 'build', 'official-content.md', '-o', 'official.docx'], { cwd: app, encoding: 'utf8' });
  if (built.status !== 0) fail(`official build exited ${built.status}\n${built.stderr}`);
  if (!/built-in template "gbt9704"/.test(built.stdout)) fail('an official document did not get the GB/T 9704 template');

  console.log(`pack smoke test passed: ${sections} sections from the installed packages, GB/T 9704 for 公文`);
} finally {
  rmSync(work, { recursive: true, force: true });
}
