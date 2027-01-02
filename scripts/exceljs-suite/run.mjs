/**
 * Runs ExcelJS 4.4.0's own tests against `@xcelljs/compat` and compares
 * what fails with `known-failures.json`: a failure that is not listed, or a
 * listed one that passes, ends the run with 1.
 *
 *   pnpm exceljs:suite             the compat package, built before
 *   pnpm exceljs:suite --baseline  ExcelJS itself, which passes all of them
 *
 * The tests are ExcelJS's and are not kept here. They are fetched at one
 * commit, whose hash git checks, and run with the packages this folder's
 * lockfile names, apart from the workspace.
 */
import { spawnSync } from 'node:child_process';
import {
  existsSync,
  mkdirSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const REPOSITORY = 'https://github.com/exceljs/exceljs.git';
/** The tag v4.4.0. */
const COMMIT = 'ac96f9a61e9799c7776bd940f05c4a51d7200209';

const here = fileURLToPath(new URL('.', import.meta.url));
const root = join(here, '..', '..');
const source = join(here, 'node_modules', '.cache', `exceljs-${COMMIT}`);
const library = join(root, 'packages', 'compat', 'dist', 'index.js');
const baseline = process.argv.includes('--baseline');

/** Where the pass rate is published; each has to say what was measured. */
const PUBLISHED = [
  'README.md',
  'README.ko.md',
  'apps/docs/migration.md',
  'apps/docs/ko/migration.md',
];

/**
 * Tests of ExcelJS's inner classes, built by hand from its own `lib`. They
 * say nothing about a library with the same API, so they are left out of
 * the count rather than listed as failures.
 */
const INNER =
  'spec/unit/doc/@(anchor|cell|column|defined-names|range|row|worksheet-writer).spec.js';

function run(command, args, options = {}) {
  const done = spawnSync(command, args, { stdio: 'inherit', ...options });
  if (done.error) throw done.error;
  return done.status;
}

function must(command, args, options) {
  const status = run(command, args, options);
  if (status !== 0) fail(`${command} ${args.join(' ')} ended with ${status}`);
}

function fail(message) {
  console.error(message);
  process.exit(1);
}

function prepare() {
  if (!existsSync(join(here, 'node_modules', 'mocha')))
    must(
      'pnpm',
      [
        'install',
        '--ignore-workspace',
        '--ignore-scripts',
        '--frozen-lockfile',
      ],
      { cwd: here },
    );
  if (existsSync(source)) return;
  // Made under another name, so a fetch cut short is not taken for a whole one.
  const partial = `${source}.partial`;
  rmSync(partial, { recursive: true, force: true });
  mkdirSync(partial, { recursive: true });
  const git = (...args) => must('git', args, { cwd: partial });
  git('init', '--quiet');
  git('fetch', '--quiet', '--depth', '1', REPOSITORY, COMMIT);
  git(
    '-c',
    'core.autocrlf=false',
    '-c',
    'advice.detachedHead=false',
    'checkout',
    '--quiet',
    COMMIT,
  );
  // Some tests write here and expect the folder.
  mkdirSync(join(partial, 'spec', 'out'), { recursive: true });
  renameSync(partial, source);
}

/** Every test and every failure, as `<file> > <title>`. */
function measure() {
  const report = join(source, 'report.json');
  rmSync(report, { force: true });
  const tests = spawnSync(
    process.execPath,
    [
      join(here, 'node_modules', 'mocha', 'bin', 'mocha.js'),
      '--require',
      join(here, 'setup.cjs'),
      '--recursive',
      'spec/integration',
      'spec/end-to-end',
      'spec/unit/doc',
      '--ignore',
      INNER,
      '--reporter',
      'json',
      '--reporter-option',
      `output=${report}`,
    ],
    {
      cwd: source,
      stdio: ['ignore', 'ignore', 'pipe'],
      maxBuffer: 64 * 1024 * 1024,
      env: {
        ...process.env,
        EXCELJS_SUITE_LIBRARY: baseline ? '' : library,
      },
    },
  );
  // The report tells what failed; the rest is what the tests print of it.
  if (!existsSync(report))
    fail(`${tests.stderr}\nthe tests did not run to their end`);
  const { passes, failures } = JSON.parse(readFileSync(report, 'utf8'));
  const nameOf = ({ file, fullTitle }) =>
    `${relative(join(source, 'spec'), file).replaceAll(sep, '/')} > ${fullTitle}`;
  return {
    passed: passes.length,
    failed: failures.map((test) => ({
      name: nameOf(test),
      message: String(test.err.message ?? '').split('\n')[0],
    })),
  };
}

/** What `from` has and `taken` has not, where a name may stand twice. */
function without(from, taken, nameOf) {
  const left = [...taken];
  return from.filter((item) => {
    const at = left.indexOf(nameOf(item));
    if (at < 0) return true;
    left.splice(at, 1);
    return false;
  });
}

prepare();
if (!baseline && !existsSync(library))
  fail(
    "packages/compat is not built: pnpm turbo build --filter='./packages/*'",
  );
const { passed, failed } = measure();
const known = JSON.parse(
  readFileSync(join(here, 'known-failures.json'), 'utf8'),
);
const total = passed + failed.length;
const problems = [];

if (total !== known.tests)
  problems.push(`${total} tests ran, and there are ${known.tests}`);

const listed = baseline
  ? []
  : Object.entries(known.failures).flatMap(([kind, tests]) =>
      tests.map(({ test, why }) => ({ kind, test, why })),
    );
for (const { name, message } of without(
  failed,
  listed.map(({ test }) => test),
  ({ name }) => name,
))
  problems.push(`fails and is not listed: ${name}\n      ${message}`);
for (const { test } of without(
  listed,
  failed.map(({ name }) => name),
  ({ test }) => test,
))
  problems.push(`is listed and passes: ${test}`);

const rate = `${passed} of ${total}`;
console.log(
  `${baseline ? 'ExcelJS 4.4.0' : '@xcelljs/compat'} passes ${rate} tests of ExcelJS 4.4.0 (${((100 * passed) / total).toFixed(1)}%)`,
);
if (!baseline) {
  for (const [kind, tests] of Object.entries(known.failures))
    console.log(`  ${String(tests.length).padStart(3)}  ${known.kinds[kind]}`);
  for (const name of PUBLISHED) {
    const text = readFileSync(join(root, name), 'utf8');
    if (!text.includes(`${passed}/${total}`))
      problems.push(`${name} does not say ${passed}/${total}`);
  }
}
if (process.env.GITHUB_STEP_SUMMARY)
  writeFileSync(
    process.env.GITHUB_STEP_SUMMARY,
    `ExcelJS 4.4.0's own tests: **${rate}** pass\n`,
    { flag: 'a' },
  );
if (problems.length > 0)
  fail(`\n${problems.map((problem) => `  - ${problem}`).join('\n')}`);
