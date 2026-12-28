// The version of the repository: one for the root and every published package,
// and the `VERSION` the core exports. Node builtins only: the release job runs
// this without `node_modules`.
//
// Usage: node scripts/version.mjs <patch|minor|major|x.y.z>
import console from 'node:console';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import process from 'node:process';
import { URL, fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('..', import.meta.url));

/** The published packages, each after the ones it depends on. */
export const PACKAGES = [
  {
    name: '@xcelljs/core',
    dir: 'packages/xcelljs',
    output: ['index.js', 'index.d.ts'],
  },
  {
    name: '@xcelljs/compat',
    dir: 'packages/compat',
    output: ['index.js', 'index.d.ts'],
  },
  { name: '@xcelljs/cli', dir: 'packages/cli', output: ['cli.js'] },
  {
    name: '@xcelljs/codemod',
    dir: 'packages/codemod',
    output: ['index.js', 'index.d.ts', 'bin.js'],
  },
];

const MANIFESTS = ['.', ...PACKAGES.map(({ dir }) => dir)].map((dir) =>
  join(dir, 'package.json'),
);
const SOURCE = 'packages/xcelljs/src/index.ts';

/** Every file that holds the version. */
export const VERSIONED = [...MANIFESTS, SOURCE];

const IN_MANIFEST = /^( {2}"version": ")([^"]+)(")/m;
const IN_SOURCE = /^(export const VERSION = ')([^']+)(')/m;
const patternOf = (file) => (file === SOURCE ? IN_SOURCE : IN_MANIFEST);

/** The version, which has to be the same in every file. */
export function readVersion() {
  const found = VERSIONED.map((file) => {
    const version = patternOf(file).exec(
      readFileSync(join(root, file), 'utf8'),
    )?.[2];
    if (version === undefined) throw new Error(`${file} has no version`);
    return { file, version };
  });
  const [{ version }] = found;
  const other = found.find((one) => one.version !== version);
  if (other)
    throw new Error(
      `package.json is at ${version}, but ${other.file} is at ${other.version}`,
    );
  return version;
}

/** The version after `version` by `level`, or `level` itself when it is one. */
export function nextVersion(version, level) {
  if (/^\d+\.\d+\.\d+$/.test(level)) return level;
  const parts = version.split('.').map(Number);
  const at = ['major', 'minor', 'patch'].indexOf(level);
  if (at < 0 || parts.length !== 3 || !parts.every(Number.isInteger))
    throw new Error(`cannot raise ${version} by ${level}`);
  return parts.map((n, i) => (i < at ? n : i === at ? n + 1 : 0)).join('.');
}

/** Writes the next version into every file, and gives it. */
export function raiseVersion(level) {
  const version = nextVersion(readVersion(), level);
  for (const file of VERSIONED) {
    const path = join(root, file);
    writeFileSync(
      path,
      readFileSync(path, 'utf8').replace(
        patternOf(file),
        (_, before, old, after) => before + version + after,
      ),
    );
  }
  return version;
}

if (
  process.argv[1] &&
  resolve(process.argv[1]) === fileURLToPath(import.meta.url)
) {
  const level = process.argv[2];
  if (!level) {
    console.error('Usage: node scripts/version.mjs <patch|minor|major|x.y.z>');
    process.exit(1);
  }
  console.log(raiseVersion(level));
}
