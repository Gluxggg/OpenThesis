#!/usr/bin/env node

import { existsSync, readFileSync } from 'node:fs';
import { dirname, parse, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';

const minimumNodeMajor = 22;
const nodeMajor = Number(process.versions.node.split('.')[0]);
if (nodeMajor < minimumNodeMajor) {
  console.error(`OpenThesis requires Node.js ${minimumNodeMajor} or newer; found ${process.versions.node}.`);
  process.exit(1);
}

const explicitRoot = process.env.OPENTHESIS_ROOT;
const scriptDirectory = dirname(fileURLToPath(import.meta.url));
const root = explicitRoot
  ? validateRoot(resolve(explicitRoot))
  : findRoot(process.cwd()) ?? findRoot(scriptDirectory);

if (!root) {
  // Copied into ~/.codex/skills on its own, the skill has no checkout to run.
  // The published CLI is the same program, so run that instead.
  if (explicitRoot) {
    console.error(`OPENTHESIS_ROOT does not point at an OpenThesis checkout: ${resolve(explicitRoot)}`);
    process.exit(1);
  }
  process.exit(runPublishedCli(process.argv.slice(2)));
}

const cli = resolve(root, 'packages/cli/dist/index.js');
if (!existsSync(cli)) {
  console.error(`OpenThesis CLI is not built at ${cli}.`);
  console.error(`Run: cd ${root} && pnpm install --frozen-lockfile && pnpm build`);
  process.exit(1);
}

const result = spawnSync(process.execPath, [cli, ...process.argv.slice(2)], {
  cwd: process.cwd(),
  stdio: 'inherit',
});
if (result.error) {
  console.error(result.error.message);
  process.exit(1);
}
process.exit(result.status ?? 1);

/**
 * Run `@openthesis/cli` from npm through npx.
 *
 * npx ships with npm next to node on Windows and in the official Node
 * installers, so the npx script beside this node is preferred; otherwise the
 * `npx` on PATH is used. Neither path goes through a shell, so arguments
 * reach the CLI exactly as given.
 */
function runPublishedCli(cliArgs) {
  const spec = '@openthesis/cli@^0.2.0';
  const besideNode = resolve(dirname(process.execPath), 'node_modules', 'npm', 'bin', 'npx-cli.js');
  const [command, args] = existsSync(besideNode)
    ? [process.execPath, [besideNode, '--yes', spec, ...cliArgs]]
    : [process.platform === 'win32' ? 'npx.cmd' : 'npx', ['--yes', spec, ...cliArgs]];
  const result = spawnSync(command, args, { cwd: process.cwd(), stdio: 'inherit' });
  if (result.error) {
    console.error(`No OpenThesis checkout was found, and running ${spec} with npx failed: ${result.error.message}`);
    console.error('Run inside the repository, set OPENTHESIS_ROOT, or install the CLI: npm install -g @openthesis/cli');
    return 1;
  }
  return result.status ?? 1;
}

function findRoot(start) {
  let current = resolve(start);
  const filesystemRoot = parse(current).root;
  while (true) {
    const valid = validateRoot(current);
    if (valid) return valid;
    if (current === filesystemRoot) return undefined;
    current = dirname(current);
  }
}

function validateRoot(candidate) {
  const packagePath = resolve(candidate, 'package.json');
  if (!existsSync(packagePath)) return undefined;
  try {
    const packageJson = JSON.parse(readFileSync(packagePath, 'utf8'));
    return packageJson.name === 'openthesis' ? candidate : undefined;
  } catch {
    return undefined;
  }
}
