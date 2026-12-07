#!/usr/bin/env node
// Publish every workspace package to npm, in dependency order.
//
//   node scripts/publish.mjs            publish what is not on npm yet
//   node scripts/publish.mjs --dry-run  pack and run `npm publish --dry-run`
//
// Each package is packed with `pnpm pack`, which rewrites the `workspace:*`
// ranges into the real versions, and the tarball is published with
// `npm publish`. npm authenticates with whatever it finds: a token in .npmrc
// on a laptop, or the OIDC identity of a GitHub Actions trusted publisher in
// CI (npm 11.5.1+). A version that is already on npm is skipped, so a failed
// run can simply be repeated.

import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const dryRun = process.argv.includes('--dry-run');
// Dependencies before their dependents.
const order = ['document-schema', 'equation-engine', 'markdown-parser', 'template-parser', 'docx-renderer', 'cli'];
const isWindows = process.platform === 'win32';

/** Run pnpm or npm. On Windows both are `.cmd` shims, which need a shell. */
function tool(name, args, options = {}) {
  const command = isWindows ? [name, ...args.map(quote)].join(' ') : name;
  return spawnSync(command, isWindows ? [] : args, { encoding: 'utf8', shell: isWindows, ...options });
}

function quote(value) {
  return /[\s"&|<>^]/.test(value) ? `"${value.replace(/"/g, '\\"')}"` : value;
}

function published(name, version) {
  const result = tool('npm', ['view', `${name}@${version}`, 'version']);
  return result.status === 0 && result.stdout.trim() === version;
}

const work = mkdtempSync(join(tmpdir(), 'openthesis-publish-'));
const done = [];
try {
  for (const directory of order) {
    const packageDir = join(root, 'packages', directory);
    const { name, version } = JSON.parse(readFileSync(join(packageDir, 'package.json'), 'utf8'));
    if (published(name, version)) {
      console.log(`- ${name}@${version} is already on npm, skipped`);
      continue;
    }

    const destination = join(work, directory);
    const pack = tool('pnpm', ['pack', '--pack-destination', destination], { cwd: packageDir });
    if (pack.status !== 0) throw new Error(`pnpm pack failed for ${name}\n${pack.stderr}`);
    const tarball = join(destination, readdirSync(destination).find(file => file.endsWith('.tgz')));

    const args = ['publish', tarball, '--access', 'public', ...(dryRun ? ['--dry-run'] : [])];
    const result = tool('npm', args, { stdio: 'inherit' });
    if (result.status !== 0) throw new Error(`npm publish failed for ${name}@${version}`);
    done.push(`${name}@${version}`);
    console.log(`${dryRun ? '✓ (dry run)' : '✓'} ${name}@${version}`);
  }
} finally {
  rmSync(work, { recursive: true, force: true });
}

console.log(done.length
  ? `\n${dryRun ? 'Would publish' : 'Published'}: ${done.join(', ')}`
  : '\nNothing to publish: every version is already on npm.');

