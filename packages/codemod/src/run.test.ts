import { afterEach, describe, expect, it, vi } from 'vitest';

import { FROM, TO } from './rewrite';
import { type Disk, run } from './run';

/** A path as `files` has it: on Windows the run asks for `D:\\w\\src`. */
const plain = (path: string): string =>
  path.replace(/^[A-Z]:/i, '').replaceAll('\\', '/');

/** A folder made of strings, in place of the disk. */
function disk(files: Record<string, string>): Disk & { files: typeof files } {
  const has = (path: string): boolean =>
    Object.keys(files).some(
      (name) => name === path || name.startsWith(`${path}/`),
    );
  return {
    files,
    folder(given) {
      const path = plain(given);
      if (path in files) return false;
      if (!has(path)) throw new Error(`no such path: ${path}`);
      return true;
    },
    list(given) {
      const path = plain(given);
      const seen = new Map<string, boolean>();
      for (const name of Object.keys(files)) {
        if (!name.startsWith(`${path}/`)) continue;
        const rest = name.slice(path.length + 1);
        const cut = rest.indexOf('/');
        seen.set(cut === -1 ? rest : rest.slice(0, cut), cut !== -1);
      }
      // Handed back in an order nobody would choose, so that a run
      // sorting them is the only reason the answer comes out stable.
      return [...seen]
        .map(([name, directory]) => ({ name, directory, link: false }))
        .reverse();
    },
    read: (path) => files[plain(path)] ?? '',
    write(path, text) {
      files[plain(path)] = text;
    },
  };
}

/** Runs over a made-up folder and gives back what it said and did. */
function going(
  files: Record<string, string>,
  ...args: string[]
): { code: number; said: string[]; files: Record<string, string> } {
  const said: string[] = [];
  const it = disk(files);
  const code = run(args, it, (line) => said.push(line), '/w');
  return { code, said, files: it.files };
}

describe('the command line', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('moves the paths in every file it reads and says what it did', () => {
    const { code, said, files } = going(
      {
        '/w/src/a.ts': `import a from '${FROM}';\n`,
        '/w/src/deep/b.mts': `export { B } from '${FROM}';\n`,
        '/w/src/c.css': `@import '${FROM}';\n`,
        '/w/src/d.ts': `import d from './d';\n`,
      },
      '/w/src',
    );
    expect(code).toBe(0);
    expect(files['/w/src/a.ts']).toBe(`import a from '${TO}';\n`);
    expect(files['/w/src/deep/b.mts']).toBe(`export { B } from '${TO}';\n`);
    // Not a file it reads, so not touched.
    expect(files['/w/src/c.css']).toBe(`@import '${FROM}';\n`);
    expect(said).toEqual(['xcell-codemod: moved 2 paths in 2 files.']);
  });

  it('says a file and a line for every place it will not touch', () => {
    const { code, said } = going(
      { '/w/src/a.ts': `declare module '${FROM}' {}\n` },
      '/w/src',
    );
    expect(code).toBe(0);
    expect(said[0]).toMatch(/^src\/a\.ts:1:16 augment — /);
    expect(said[1]).toBe('xcell-codemod: nothing to move in 1 file.');
  });

  it('walks a folder the same way however the disk hands it over', () => {
    const files: Record<string, string> = {
      '/w/p/b.ts': `declare module '${FROM}' {}\n`,
      '/w/p/a.ts': `declare module '${FROM}' {}\n`,
      '/w/p/z/c.ts': `declare module '${FROM}' {}\n`,
    };
    const first = going({ ...files }, '/w/p').said;
    expect(first.slice(0, 3).map((line) => line.split(':')[0])).toEqual([
      'p/a.ts',
      'p/b.ts',
      'p/z/c.ts',
    ]);
  });

  it('passes over node_modules, .git and anything behind a link', () => {
    const said: string[] = [];
    const code = run(
      ['/w/p'],
      {
        folder: (path) => !path.endsWith('.ts'),
        list: (path) =>
          path === '/w/p'
            ? [
                { name: 'node_modules', directory: true, link: false },
                { name: '.git', directory: true, link: false },
                { name: 'linked', directory: true, link: true },
                { name: 'a.ts', directory: false, link: true },
              ]
            : [{ name: 'in.ts', directory: false, link: false }],
        read: () => `import a from '${FROM}';\n`,
        write: () => {
          throw new Error('nothing under those should be written');
        },
      },
      (line) => said.push(line),
      '/w',
    );
    expect(code).toBe(0);
    expect(said).toEqual(['xcell-codemod: nothing to move in 0 files.']);
  });

  it('takes a file named outright, and leaves the rest of its folder', () => {
    const { code, files } = going(
      {
        '/w/src/a.ts': `import a from '${FROM}';\n`,
        '/w/src/b.ts': `import b from '${FROM}';\n`,
      },
      '/w/src/a.ts',
    );
    expect(code).toBe(0);
    expect(files['/w/src/a.ts']).toBe(`import a from '${TO}';\n`);
    expect(files['/w/src/b.ts']).toBe(`import b from '${FROM}';\n`);
    // A file it does not read, named outright, is still not read.
    expect(going({ '/w/a.css': 'x' }, '/w/a.css').said).toEqual([
      'xcell-codemod: nothing to move in 0 files.',
    ]);
  });

  it('leaves a file alone when its bytes are not UTF-8, and says so', () => {
    const said: string[] = [];
    const code = run(
      ['/w/p'],
      {
        folder: (path) => !path.endsWith('.ts'),
        list: () => [{ name: 'legacy.ts', directory: false, link: false }],
        // The disk could not read it back byte for byte.
        read: () => undefined,
        write: () => {
          throw new Error('a file it cannot read must not be written');
        },
      },
      (line) => said.push(line),
      '/w',
    );
    expect(code).toBe(0);
    expect(said).toEqual([
      'p/legacy.ts:1:1 encoding — these bytes are not UTF-8, so the file is left exactly as it is',
      'xcell-codemod: nothing to move in 1 file.',
    ]);
  });

  it('counts a file named twice as the one file it is', () => {
    const { code, said } = going(
      { '/w/src/a.ts': `import a from '${FROM}';\n` },
      '/w/src',
      '/w/src/a.ts',
    );
    expect(code).toBe(0);
    expect(said).toEqual(['xcell-codemod: moved 1 path in 1 file.']);
  });

  it('writes nothing under --check, and ends non-zero if it would have', () => {
    const was = `import a from '${FROM}';\n`;
    const { code, said, files } = going({ '/w/a.ts': was }, '--check', '/w');
    expect(code).toBe(1);
    expect(files['/w/a.ts']).toBe(was);
    expect(said).toEqual(['xcell-codemod: would move 1 path in 1 file.']);
    // A note is a place to look at, not a failure: on its own it leaves
    // the code at 0, so --check can stand in a build.
    const quiet = going(
      { '/w/a.ts': `declare module '${FROM}' {}\n` },
      '--check',
      '/w',
    );
    expect(quiet.code).toBe(0);
  });

  it('runs on where it was called from when no path is given', () => {
    const { code, files } = going({ '/w/a.ts': `import a from '${FROM}';\n` });
    expect(code).toBe(0);
    expect(files['/w/a.ts']).toBe(`import a from '${TO}';\n`);
  });

  it('turns down a path that is not there, and an option it does not know', () => {
    const missing = going({ '/w/a.ts': '' }, '/w/gone');
    expect(missing.code).toBe(2);
    expect(missing.said).toEqual([
      'xcell-codemod: there is nothing at "gone".',
    ]);
    // One outside the folder it was called from is named in full.
    const away = going({ '/w/a.ts': '' }, '/elsewhere');
    expect(away.said).toEqual([
      'xcell-codemod: there is nothing at "/elsewhere".',
    ]);
    const odd = going({ '/w/a.ts': '' }, '--deep');
    expect(odd.code).toBe(2);
    expect(odd.said).toEqual([
      'xcell-codemod: there is no option "--deep". Try --help.',
    ]);
  });

  it('moves the calls as well under --native', () => {
    const { code, said, files } = going(
      {
        '/w/a.ts': `import { Workbook } from '${FROM}';\nnew Workbook().addWorksheet('S');\n`,
        '/w/b.ts': `import { Workbook } from '${FROM}';\nnew Workbook().eachSheet(f);\n`,
      },
      '--native',
      '/w',
    );
    expect(code).toBe(0);
    expect(files['/w/a.ts']).toBe(
      `import { Workbook } from '@xcelljs/core';\nnew Workbook().addSheet('S');\n`,
    );
    // The one that does not move whole stops at the first step's work,
    // with its path on compat.
    expect(files['/w/b.ts']).toBe(
      `import { Workbook } from '${TO}';\nnew Workbook().eachSheet(f);\n`,
    );
    expect(said[0]).toMatch(/^b\.ts:2:1 uncovered — /);
    expect(said.at(-1)).toBe('xcell-codemod: made 3 changes in 2 files.');
  });

  it('counts the same work without writing it under --native --check', () => {
    const given = `import { Workbook } from '${FROM}';\nnew Workbook().addWorksheet('S');\n`;
    const { code, said, files } = going(
      { '/w/a.ts': given },
      '--native',
      '--check',
      '/w',
    );
    expect(code).toBe(1);
    expect(files['/w/a.ts']).toBe(given);
    expect(said.at(-1)).toBe('xcell-codemod: would make 2 changes in 1 file.');
  });

  it('shows what it does when asked, and touches nothing', () => {
    for (const flag of ['-h', '--help']) {
      const { code, said, files } = going(
        { '/w/a.ts': `import a from '${FROM}';\n` },
        flag,
      );
      expect(code).toBe(0);
      expect(said[0]).toContain('Usage:');
      expect(files['/w/a.ts']).toBe(`import a from '${FROM}';\n`);
    }
  });
});
