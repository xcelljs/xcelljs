import { describe, expect, it } from 'vitest';

import { FROM, TO, rewriteSource } from './rewrite';

describe('the compat-mode rewrite', () => {
  it('changes the path of every way a file can name the package', () => {
    const given = [
      `import ExcelJS from '${FROM}';`,
      `import * as Excel from "${FROM}";`,
      `import { Workbook } from '${FROM}';`,
      `import type { Worksheet } from '${FROM}';`,
      `import '${FROM}';`,
      `export { Workbook } from '${FROM}';`,
      `export * from '${FROM}';`,
      `const x = require('${FROM}');`,
      `const y = await import('${FROM}');`,
    ].join('\n');
    const done = rewriteSource(given);
    expect(done.changed).toBe(9);
    expect(done.notes).toEqual([]);
    expect(done.code).toBe(given.split(FROM).join(TO));
  });

  it('keeps the quotes the file was written with', () => {
    expect(rewriteSource(`import a from "${FROM}";`).code).toBe(
      `import a from "${TO}";`,
    );
    expect(rewriteSource(`const a = require('${FROM}');`).code).toBe(
      `const a = require('${TO}');`,
    );
  });

  it('leaves every space and comment where it was', () => {
    const given = `// top\nimport  ExcelJS  from   '${FROM}' ;  // tail\n\n\tconst wb = new ExcelJS.Workbook();\n`;
    expect(rewriteSource(given).code).toBe(
      `// top\nimport  ExcelJS  from   '${TO}' ;  // tail\n\n\tconst wb = new ExcelJS.Workbook();\n`,
    );
  });

  it('gives the same answer run again on its own output', () => {
    const given = `import ExcelJS from '${FROM}';\nimport x from '${FROM}/dist/es5';\n`;
    const once = rewriteSource(given);
    const twice = rewriteSource(once.code);
    expect(twice.code).toBe(once.code);
    // The path it cannot take is still named the second time.
    expect(twice.notes.map((n) => n.kind)).toEqual(['deep']);
    expect(twice.changed).toBe(0);
  });

  it('names a path that reaches inside the package', () => {
    const done = rewriteSource(
      `import a from '${FROM}';\nimport b from '${FROM}/dist/exceljs.min.js';\n`,
    );
    expect(done.changed).toBe(1);
    expect(done.notes).toEqual([
      {
        line: 2,
        column: 15,
        kind: 'deep',
        text: `${FROM}/dist/exceljs.min.js`,
        why: expect.stringContaining('inner paths'),
      },
    ]);
  });

  it('names a path the program works out for itself', () => {
    const done = rewriteSource(
      ['const name = `${base}/exceljs`;', 'const a = require(name);'].join(
        '\n',
      ),
    );
    expect(done.changed).toBe(0);
    expect(done.notes).toEqual([]);
    const said = rewriteSource('const a = require(`${dir}/exceljs`);');
    expect(said.notes).toEqual([
      {
        line: 1,
        column: 11,
        kind: 'computed',
        text: 'require(`${dir}/exceljs`)',
        why: expect.stringContaining('while the program runs'),
      },
    ]);
    const too = rewriteSource('const a = await import(`./${n}/exceljs`);');
    expect(too.notes[0]!.kind).toBe('computed');
  });

  it('says nothing about a call that is no import at all', () => {
    const done = rewriteSource(
      [
        'read(name);',
        'other.require(name);',
        'wb.load();',
        'thing.mock(name);',
        // Not an identifier before `.mock`, so no test double either.
        'deep.nested.mock(name);',
        'jest.spyOn(a, "b");',
      ].join('\n'),
    );
    expect(done).toEqual({ code: expect.any(String), changed: 0, notes: [] });
  });

  it('names a test double rather than moving it', () => {
    const done = rewriteSource(
      [
        `jest.mock('${FROM}');`,
        `vi.mock("${FROM}/dist/es5", () => ({}));`,
        `vi.mock('./sheet');`,
        `vi.mock(name);`,
      ].join('\n'),
    );
    expect(done.changed).toBe(0);
    expect(done.notes.map((n) => [n.line, n.kind, n.text])).toEqual([
      [1, 'mock', `jest.mock('${FROM}')`],
      [2, 'mock', `vi.mock("${FROM}/dist/es5")`],
    ]);
  });

  it('reads a file by the name it is given', () => {
    // A `.tsx` file is read as JSX, where `<T>` is a tag and not a cast.
    const given = `import a from '${FROM}';\nconst el = <div>{a}</div>;\n`;
    expect(rewriteSource(given, 'app.tsx').changed).toBe(1);
    expect(rewriteSource(`import a from '${FROM}';`, 'a.jsx').changed).toBe(1);
    for (const name of ['a.js', 'a.mjs', 'a.cjs'])
      expect(rewriteSource(`const a = require('${FROM}');`, name).changed).toBe(
        1,
      );
  });

  it('takes the other ways a path can be written', () => {
    const given = [
      `import ExcelJS = require('${FROM}');`,
      `type W = import('${FROM}').Workbook;`,
      `let x: typeof import('${FROM}');`,
      `const where = require.resolve('${FROM}');`,
    ].join('\n');
    const done = rewriteSource(given);
    expect(done.changed).toBe(4);
    // The `import =` is moved, and said to hold only in a CommonJS build.
    expect(done.notes.map((n) => n.kind)).toEqual(['construct']);
    expect(done.code).toBe(given.split(FROM).join(TO));
  });

  it('takes a JSDoc type in a checked JavaScript file', () => {
    // The parser hangs JSDoc off the node rather than making it a child,
    // and a checked-JS project keeps every one of its types there.
    const done = rewriteSource(
      `/** @type {import('${FROM}').Workbook} */\nlet wb;\n`,
      'book.js',
    );
    expect(done.changed).toBe(1);
    expect(done.code).toBe(
      `/** @type {import('${TO}').Workbook} */\nlet wb;\n`,
    );
  });

  it('names a `declare module` rather than moving it', () => {
    const done = rewriteSource(
      `declare module '${FROM}' {\n  interface Row {\n    q: number;\n  }\n}\n`,
    );
    expect(done.changed).toBe(0);
    expect(done.notes).toEqual([
      {
        line: 1,
        column: 16,
        kind: 'augment',
        text: FROM,
        why: expect.stringContaining('about the types'),
      },
    ]);
    // A module that is not this package is nobody's business here.
    expect(rewriteSource(`declare module 'other' {}`).notes).toEqual([]);
    expect(rewriteSource(`declare namespace N {}`).notes).toEqual([]);
  });

  it('names the whole family of test doubles', () => {
    const done = rewriteSource(
      [
        `jest.unmock('${FROM}');`,
        `vi.doMock('${FROM}');`,
        `jest.requireActual('${FROM}');`,
        `vi.importActual('${FROM}');`,
        `jest.requireMock('${FROM}');`,
      ].join('\n'),
    );
    expect(done.changed).toBe(0);
    expect(done.notes.map((n) => n.text)).toEqual([
      `jest.unmock('${FROM}')`,
      `vi.doMock('${FROM}')`,
      `jest.requireActual('${FROM}')`,
      `vi.importActual('${FROM}')`,
      `jest.requireMock('${FROM}')`,
    ]);
  });

  it('says so where the name turns up somewhere it does not know', () => {
    // The point of this one is that nothing goes by in silence: a shape
    // no one thought of comes back as a note instead of being skipped.
    const done = rewriteSource(
      `const loaders = { '${FROM}': load };\nconfig.alias('${FROM}/dist/es5');\n`,
    );
    expect(done.changed).toBe(0);
    expect(done.notes.map((n) => [n.line, n.kind, n.text])).toEqual([
      [1, 'unknown', FROM],
      [2, 'unknown', `${FROM}/dist/es5`],
    ]);
    // A string that is no package name of ours is left in peace.
    expect(rewriteSource(`const a = 'exceljs-like';`).notes).toEqual([]);
  });

  it('leaves a `require` the file made for itself alone', () => {
    // A `require` that is a parameter or a variable loads nothing: moving
    // its path changes what the call answers.
    for (const given of [
      `function load(require) {\n  return require('${FROM}');\n}`,
      `function load(require) {\n  return require.resolve('${FROM}');\n}`,
      `const require = make();\nconst a = require('${FROM}');`,
      // A pattern binds the name just as plainly.
      `function run({ require }) {\n  return require('${FROM}');\n}`,
      `const { require } = deps;\nconst a = require('${FROM}');`,
    ]) {
      const done = rewriteSource(given);
      expect(done.code).toBe(given);
      expect(done.notes.map((n) => n.kind)).toEqual(['shadowed']);
    }
    // One that names something else is nobody's business.
    expect(
      rewriteSource(`function load(require) {\n  return require('fs');\n}`)
        .notes,
    ).toEqual([]);
  });

  it('leaves what a test double is given to the double', () => {
    // The `import()` in there says what is being stood in for, not what
    // the file imports: moving it stands the new package in instead.
    const given = `vi.mock(import('${FROM}'), () => ({}));`;
    const done = rewriteSource(given);
    expect(done.code).toBe(given);
    expect(done.changed).toBe(0);
    expect(done.notes.map((n) => [n.kind, n.text])).toEqual([
      ['mock', `vi.mock(import('${FROM}'))`],
    ]);
    // And a double given something that names nothing of ours is quiet.
    expect(
      rewriteSource(`vi.mock(import('./sheet'), () => ({}));`).notes,
    ).toEqual([]);
    // What the string **says** is what counts, not how it is spelled:
    // Vitest stands in for the package either way.
    const escaped = rewriteSource(
      `vi.mock(import('ex\\u0063eljs'), () => ({}));`,
    );
    expect(escaped.changed).toBe(0);
    expect(escaped.notes.map((n) => n.kind)).toEqual(['mock']);
    // One string is enough, and the rest of them are not looked at.
    const among = rewriteSource(`vi.mock(pick('${FROM}', './b'), () => ({}));`);
    expect(among.changed).toBe(0);
    expect(among.notes.map((n) => n.kind)).toEqual(['mock']);
    // A path the file builds up is a path all the same. Said as the
    // double's, once — not as a place nothing knew about.
    const built = rewriteSource(
      'vi.mock(`' + FROM + '/dist/${edition}`, () => ({}));',
    );
    expect(built.changed).toBe(0);
    expect(built.notes.map((n) => n.kind)).toEqual(['mock']);
    // Once, and for the one reason that is true. A second word under a
    // double would send the reader after a different, wrong one.
    const inside = rewriteSource(
      'vi.mock(import(`' + FROM + '/dist/${edition}`), () => ({}));',
    );
    expect(inside.changed).toBe(0);
    expect(inside.notes.map((n) => n.kind)).toEqual(['mock']);
  });

  it('names a path the file builds up from the package name', () => {
    // `require(mod)` elsewhere says nothing at all, so the template is
    // the only place this can be seen.
    const done = rewriteSource(
      `const mod = \`${FROM}/dist/\${edition}\`;\nconst a = require(mod);`,
    );
    expect(done.changed).toBe(0);
    expect(done.notes.map((n) => [n.line, n.kind])).toEqual([[1, 'unknown']]);
    // A template that starts somewhere else is left in peace.
    expect(rewriteSource('const m = `./${a}/exceljs`;').notes).toEqual([]);
  });

  it('says that `import = require` is the `module` setting’s to judge', () => {
    const done = rewriteSource(`import ExcelJS = require('${FROM}');`);
    expect(done.changed).toBe(1);
    expect(done.notes.map((n) => n.kind)).toEqual(['construct']);
    expect(done.notes[0]!.why).toContain('TS1471');
    // And it names the setting that does take it, and the one under
    // which nothing resolves compat at all. All three were measured.
    expect(done.notes[0]!.why).toContain('nodenext');
    expect(done.notes[0]!.why).toContain('commonjs');
    // A deep one is named twice over: the construct and the path.
    expect(
      rewriteSource(`import A = require('${FROM}/dist/es5');`).notes.map(
        (n) => n.kind,
      ),
    ).toEqual(['construct', 'deep']);
    // Someone else's module is not this codemod's business.
    expect(rewriteSource(`import A = require('other');`).notes).toEqual([]);
  });

  it('leaves a file that never names the package alone', () => {
    const given = `import { readFile } from 'node:fs/promises';\n`;
    expect(rewriteSource(given)).toEqual({
      code: given,
      changed: 0,
      notes: [],
    });
  });

  it('takes a call with no arguments at all', () => {
    expect(rewriteSource('require();\nmock();\n').notes).toEqual([]);
  });
});

describe('what it leaves exactly as it found it', () => {
  it('keeps a byte order mark and the line endings the file had', () => {
    const bom = `\uFEFFimport a from '${FROM}';\r\nimport b from '${FROM}';\r\n`;
    const done = rewriteSource(bom);
    expect(done.changed).toBe(2);
    expect(done.code).toBe(
      `\uFEFFimport a from '${TO}';\r\nimport b from '${TO}';\r\n`,
    );
  });

  it('leaves a file that does not parse alone, and says why', () => {
    const bad = `import a from '${FROM}'\nfunction (  {{{\n`;
    const done = rewriteSource(bad, 'broken.ts');
    expect(done.code).toBe(bad);
    expect(done.changed).toBe(0);
    expect(done.notes).toEqual([
      {
        line: 2,
        column: 10,
        kind: 'broken',
        text: 'broken.ts',
        why: expect.stringContaining('does not parse'),
      },
    ]);
  });
});
