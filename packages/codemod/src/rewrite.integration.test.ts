import { readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { describe, expect, it } from 'vitest';

import { FROM, TO, rewriteSource } from './rewrite';
import { type Disk, run } from './run';

/**
 * Runs the rewritten text as a module and gives back what it exports. It
 * runs inside this package's `node_modules`, where `@xcelljs/compat`
 * resolves as it would in a project that depends on it.
 */
async function runs(code: string, ext: string): Promise<unknown> {
  const where = await mkdtemp(
    join(import.meta.dirname, '..', 'node_modules', '.codemod-run-'),
  );
  try {
    const file = join(where, `run.${ext}`);
    await writeFile(file, code, 'utf8');
    return (await import(pathToFileURL(file).href)) as unknown;
  } finally {
    await rm(where, { recursive: true, force: true });
  }
}

describe('what the rewrite leaves behind', () => {
  // The point of `compat` mode is that the file still runs. These take the
  // four ways ExcelJS is brought in — the README's own among them — rewrite
  // them, and run the result against the built @xcelljs/compat.
  it.each([
    ['the default import the README uses', `import ExcelJS from '${FROM}';`],
    ['a namespace import', `import * as ExcelJS from '${FROM}';`],
    ['a named import', `import { Workbook } from '${FROM}';`],
  ])('runs after %s', async (_what, line) => {
    const done = rewriteSource(line);
    expect(done.changed).toBe(1);
    const made = await runs(
      `${done.code}\nconst Book = ${line.includes('{') ? 'Workbook' : 'ExcelJS.Workbook'};\nconst wb = new Book();\nwb.addWorksheet('S').getCell('A1').value = 42;\nexport const read = wb.getWorksheet('S').getCell('A1').value;\n`,
      'mjs',
    );
    expect(made).toMatchObject({ read: 42 });
  });

  it('runs after a require', async () => {
    const done = rewriteSource(`const ExcelJS = require('${FROM}');`, 'a.cjs');
    expect(done.changed).toBe(1);
    const made = await runs(
      `${done.code}\nconst wb = new ExcelJS.Workbook();\nwb.addWorksheet('S').getCell('A1').value = 42;\nmodule.exports.read = wb.getWorksheet('S').getCell('A1').value;\n`,
      'cjs',
    );
    expect(made).toMatchObject({ read: 42 });
  });
});

describe('the command line over a real folder', () => {
  /** The disk itself, as the shipped `xcell-codemod` hands it over. */
  const real: Disk = {
    list: (path) =>
      readdirSync(path, { withFileTypes: true }).map((entry) => ({
        name: entry.name,
        directory: entry.isDirectory(),
        link: entry.isSymbolicLink(),
      })),
    folder: (path) => statSync(path).isDirectory(),
    read: (path) => readFileSync(path, 'utf8'),
    write: (path, text) => {
      writeFileSync(path, text, 'utf8');
    },
  };

  it('moves a small project, then has nothing left to say about it', async () => {
    const where = await mkdtemp(
      join(import.meta.dirname, '..', 'node_modules', '.codemod-tree-'),
    );
    try {
      const put = async (name: string, text: string): Promise<void> => {
        await mkdir(join(where, dirname(name)), { recursive: true });
        await writeFile(join(where, name), text, 'utf8');
      };
      await put(
        'src/book.ts',
        `import ExcelJS from '${FROM}';\nexport default ExcelJS;\n`,
      );
      await put('src/read.mts', `export { Workbook } from '${FROM}';\n`);
      await put('src/types.ts', `declare module '${FROM}' {}\n`);
      await put('src/notes.md', `see ${FROM}\n`);
      await put('node_modules/dep/index.js', `require('${FROM}');\n`);

      const said: string[] = [];
      expect(run([where], real, (line) => said.push(line), where)).toBe(0);
      expect(said.at(-1)).toBe('xcell-codemod: moved 2 paths in 2 files.');
      expect(said.filter((line) => line.includes(' augment — '))).toHaveLength(
        1,
      );

      const read = async (name: string): Promise<string> =>
        readFile(join(where, name), 'utf8');
      expect(await read('src/book.ts')).toContain(`from '${TO}'`);
      expect(await read('src/read.mts')).toContain(`from '${TO}'`);
      // Not a file it reads, and a folder it passes over: both untouched.
      expect(await read('src/notes.md')).toContain(FROM);
      expect(await read('node_modules/dep/index.js')).toContain(FROM);

      // Run again and there is nothing left to move — the same input
      // twice gives the same answer, so a build can check with --check.
      const again: string[] = [];
      expect(
        run(['--check', where], real, (line) => again.push(line), where),
      ).toBe(0);
      expect(again.at(-1)).toMatch(/nothing to move in 3 files\.$/);
    } finally {
      await rm(where, { recursive: true, force: true });
    }
  });
});
