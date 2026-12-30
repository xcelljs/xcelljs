#!/usr/bin/env node
/**
 * Packaging smoke test: what somebody who installs the packages gets.
 *
 * Workspace tests resolve the packages through the workspace. This installs
 * their tarballs into a project outside it, and there imports them, requires
 * them, type-checks against them and runs both commands.
 *
 * Usage: node scripts/smoke-packages.mjs [dir]
 *
 * `dir` holds tarballs that are already packed. Without it they are packed
 * first, from the `dist` of the last `pnpm build`.
 */
import { spawnSync } from 'node:child_process';
import console from 'node:console';
import { mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import process from 'node:process';
import { URL, fileURLToPath } from 'node:url';

import { PACKAGES, readVersion } from './version.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const version = readVersion();
const project = mkdtempSync(join(tmpdir(), 'xcelljs-smoke-'));

/**
 * On Windows `npm` is `npm.cmd`, which only a shell runs. A shell takes one
 * line, so the arguments are quoted here: a path may hold a space.
 */
function start(command, args, options) {
  if (process.platform !== 'win32' || command === process.execPath)
    return spawnSync(command, args, options);
  const line = [command, ...args.map((arg) => `"${arg}"`)].join(' ');
  return spawnSync(line, { ...options, shell: true });
}

function run(command, args, cwd = project) {
  const { status, stdout, stderr, error } = start(command, args, {
    cwd,
    encoding: 'utf8',
  });
  if (status !== 0)
    throw new Error(
      `${command} ${args.join(' ')} failed:\n${error ?? ''}${stdout}${stderr}`,
    );
  return stdout.trim();
}

function same(what, got, expected) {
  if (got !== expected)
    throw new Error(`${what}: expected ${expected}, got ${got}`);
  console.log(`  ok  ${what}`);
}

/** Where a project may have `Blob` and `ReadableStream` from. */
const TYPES = {
  '@types/node': '26.6.12',
  '@cloudflare/workers-types': '5.20261223.1',
  'bun-types': '1.5.0',
};

const RUN = `
  const wb = new Workbook();
  wb.addSheet('Data').cell('A1').value = 'hello';
  const again = await Workbook.read(await wb.write());
  const old = new Old();
  old.addWorksheet('Data').getCell('A1').value = 'hello';
  const older = new Old();
  await older.xlsx.load(await old.xlsx.writeBuffer());
  console.log(VERSION, again.sheet('Data').cell('A1').text, older.getWorksheet('Data').getCell('A1').value);
`;

try {
  let from = process.argv[2] && resolve(process.argv[2]);
  if (!from) {
    from = join(project, 'tarballs');
    for (const { dir } of PACKAGES)
      run('pnpm', ['pack', '--pack-destination', from], join(root, dir));
  }
  const tarballs = readdirSync(from)
    .filter((file) => file.endsWith('.tgz'))
    .map((file) => join(from, file));
  same('one tarball for each package', tarballs.length, PACKAGES.length);

  writeFileSync(join(project, 'package.json'), '{ "private": true }\n');
  // TypeScript is the codemod's own dependency; the types below are checked with it.
  run('npm', ['install', '--no-audit', '--no-fund', ...tarballs]);
  const installed = JSON.parse(run('npm', ['ls', '--json', '--all']));
  for (const { name } of PACKAGES)
    same(
      `${name} is installed`,
      installed.dependencies[name]?.version,
      version,
    );
  same(
    'one copy of the core',
    readdirSync(join(project, 'node_modules/@xcelljs/compat')).includes(
      'node_modules',
    ),
    false,
  );

  const expected = `${version} hello hello`;
  writeFileSync(
    join(project, 'esm.mjs'),
    `import { VERSION, Workbook } from '@xcelljs/core';
     import { Workbook as Old } from '@xcelljs/compat';
     import '@xcelljs/codemod';
     ${RUN}`,
  );
  same('import', run(process.execPath, ['esm.mjs']), expected);
  writeFileSync(
    join(project, 'cjs.cjs'),
    `const { VERSION, Workbook } = require('@xcelljs/core');
     const { Workbook: Old } = require('@xcelljs/compat');
     require('@xcelljs/codemod');
     (async () => {${RUN}})();`,
  );
  same('require', run(process.execPath, ['cjs.cjs']), expected);

  run('npm', [
    ...['install', '--no-audit', '--no-fund'],
    ...Object.entries(TYPES).map(([name, at]) => `${name}@${at}`),
  ]);
  writeFileSync(
    join(project, 'types.mts'),
    `import { Workbook, type Worksheet } from '@xcelljs/core';
     import ExcelJS from '@xcelljs/compat';
     export const ws: Worksheet = new Workbook().addSheet('Data');
     export const old: ExcelJS.Worksheet = new ExcelJS.Workbook().addWorksheet('Data');
     // What a Blob takes, which a Uint8Array over any buffer is not.
     export const bytes: Promise<Uint8Array<ArrayBuffer>>[] = [
       new Workbook().write(),
       new ExcelJS.Workbook().xlsx.writeBuffer(),
       new ExcelJS.Workbook().csv.writeBuffer(),
     ];
     // @ts-expect-error a Date is refused
     ws.cell('A1').value = new Date();
     // @ts-expect-error a path is not a file's bytes
     void Workbook.read('book.xlsx');\n`,
  );
  for (const [where, lib, types] of [
    ['the DOM library', ['es2023', 'dom', 'dom.iterable'], []],
    ['neither', ['es2023'], []],
    ...Object.keys(TYPES).map((name) => [name, ['es2023'], [name]]),
  ]) {
    writeFileSync(
      join(project, 'tsconfig.json'),
      JSON.stringify({
        compilerOptions: {
          noEmit: true,
          strict: true,
          skipLibCheck: false,
          module: 'nodenext',
          target: 'es2023',
          lib,
          types,
        },
        files: ['types.mts'],
      }),
    );
    run(process.execPath, ['node_modules/typescript/bin/tsc']);
    console.log(`  ok  types with ${where}`);
  }

  const bin = (name, ...args) =>
    run('npm', ['exec', '--offline', '--', name, ...args]);
  same('xcell --version', bin('xcell', '--version'), version);
  writeFileSync(join(project, 'data.csv'), 'a,b\n1,2\n');
  bin('xcell', 'convert', 'data.csv', '-o', 'data.xlsx');
  bin('xcell', 'validate', 'data.xlsx');
  console.log('  ok  xcell convert and validate');
  writeFileSync(join(project, 'old.mjs'), "import ExcelJS from 'exceljs';\n");
  bin('xcell-codemod', 'old.mjs');
  run(process.execPath, ['old.mjs']);
  console.log('  ok  xcell-codemod');
  console.log(
    `packages: ${version} works installed, on Node.js ${process.version}`,
  );
} finally {
  rmSync(project, { recursive: true, force: true });
}
