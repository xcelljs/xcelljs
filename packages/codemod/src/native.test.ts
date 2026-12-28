import { describe, expect, it } from 'vitest';

import { NATIVE, rewriteNative } from './native';
import { FROM, TO } from './rewrite';

/** The kinds said over one file, in the order they were said. */
function said(code: string): string[] {
  return rewriteNative(code).notes.map((note) => `${note.kind} ${note.text}`);
}

describe('moving a file to the native API', () => {
  it('moves a file whose every use has a native call behind it', () => {
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `const wb = new ExcelJS.Workbook();\n` +
        `const ws = wb.addWorksheet('S');\n` +
        `const same = wb.getWorksheet('S');\n` +
        `export const bytes = await wb.xlsx.writeBuffer();\n`,
    );
    expect(done.notes).toEqual([]);
    expect(done.changed).toBe(4);
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\n` +
        `const wb = new Workbook();\n` +
        `const ws = wb.addSheet('S');\n` +
        `const same = wb.sheet('S');\n` +
        `export const bytes = await wb.write();\n`,
    );
  });

  it.each([
    [
      'a namespace import',
      `import * as X from '${FROM}';\nnew X.Workbook();\n`,
    ],
    [
      'a name of its own',
      `import { Workbook } from '${FROM}';\nnew Workbook();\n`,
    ],
    [
      'a name it renamed',
      `import { Workbook as WB } from '${FROM}';\nnew WB();\n`,
    ],
    [
      'code already on compat',
      `import { Workbook } from '${TO}';\nnew Workbook();\n`,
    ],
  ])('finds the workbook through %s', (_what, given) => {
    const done = rewriteNative(given);
    expect(done.notes).toEqual([]);
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\nnew Workbook();\n`,
    );
  });

  it('follows a workbook made and used in the one breath', () => {
    const done = rewriteNative(
      `import { Workbook } from '${FROM}';\nnew Workbook().addWorksheet('S');\n`,
    );
    expect(done.notes).toEqual([]);
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\nnew Workbook().addSheet('S');\n`,
    );
  });

  it('leaves the file alone where one use has no native call', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook();\n` +
      `const ws = wb.addWorksheet('S');\n` +
      `ws.getCell('A1').value = 42;\n`;
    const done = rewriteNative(given);
    // Whole or not at all: half of this would be a file that does not
    // run. What is kept is the first step's work — the path moved to
    // compat — which is where §7 says a file that cannot go further
    // stops.
    expect(done.code).toBe(given.replace(FROM, TO));
    expect(done.changed).toBe(1);
    expect(done.notes).toEqual([
      {
        line: 4,
        column: 1,
        kind: 'uncovered',
        text: 'Worksheet.getCell',
        why: expect.stringContaining('no call this one passes straight'),
      },
    ]);
  });

  it('says a use once, with the reason that is true', () => {
    // The call is named, and the member it was made on is not named
    // again underneath it.
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.eachSheet(() => {});\n`,
      ),
    ).toEqual(['uncovered Workbook.eachSheet']);
  });

  it('names a part of a followed value that is read, not called', () => {
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.creator = 'me';\n`,
      ),
    ).toEqual(['uncovered wb.creator']);
  });

  it('will not follow a value handed to someone else', () => {
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `send(wb);\n`,
      ),
    ).toEqual(['unfollowed wb']);
    // Being written down somewhere is the same thing.
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `const held = { wb };\n`,
      ),
    ).toEqual(['unfollowed wb']);
  });

  it('follows a name that is tied after it is declared', () => {
    const done = rewriteNative(
      `import { Workbook } from '${FROM}';\n` +
        `let later;\n` +
        `let wb;\n` +
        `wb = new Workbook();\n` +
        `wb.addWorksheet('S');\n`,
    );
    expect(done.notes).toEqual([]);
    expect(done.code).toContain(`wb.addSheet('S')`);
    // Tied again to the same kind of thing, which changes nothing: it
    // is still a workbook, so it is not a name bound over.
    const twice = rewriteNative(
      `import { Workbook } from '${FROM}';\n` +
        `let wb;\n` +
        `wb = new Workbook();\n` +
        `wb = new Workbook();\n` +
        `wb.addWorksheet('S');\n`,
    );
    expect(twice.notes).toEqual([]);
    expect(twice.code).toContain(`wb.addSheet('S')`);
  });

  it('stops where a followed name is given something else', () => {
    // Every later call on it would otherwise be moved on a guess: the
    // name would still read as a workbook's and no longer be one.
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.addWorksheet('S');\n` +
          `wb = other;\n` +
          `wb.addWorksheet('T');\n`,
      ),
    ).toEqual(['unfollowed wb']);
    // A name it never followed, given something it cannot see into, is
    // nothing to do with it.
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `other = elsewhere();\n`,
      ),
    ).toEqual([]);
  });

  it('stops where a name taken from the package is used otherwise', () => {
    // The import is about to become `@xcelljs/core`'s `Workbook` alone, so a
    // second name off it, or one standing in a type, would be left
    // pointing at nothing.
    expect(
      said(
        `import ExcelJS from '${FROM}';\n` +
          `const wb: ExcelJS.Workbook = new ExcelJS.Workbook();\n` +
          `wb.addWorksheet('S');\n`,
      ),
    ).toEqual(['imported ExcelJS']);
    expect(
      said(
        `import { Workbook, ValueType } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.addWorksheet('S');\n` +
          `use(ValueType.Number);\n`,
      ),
    ).toEqual(['imported ValueType']);
  });

  it('stops where a followed name is tied again somewhere of its own', () => {
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.addWorksheet('S');\n` +
          `function g(load) { const wb = load(); wb.addWorksheet('T'); }\n`,
      ),
    ).toEqual(['shadowed wb']);
  });

  it('says once where the package comes in by a shape it does not move', () => {
    const done = rewriteNative(
      `const A = require('${FROM}');\nconst B = require('${FROM}');\n`,
    );
    expect(done.notes.map((note) => note.kind)).toEqual(['shape']);
    expect(done.code).toBe(
      `const A = require('${TO}');\nconst B = require('${TO}');\n`,
    );
  });

  it.each([
    ['a dynamic `import()`', "const later = await import('%s');"],
    ['a `require`', "const later = require('%s');"],
    ['an `import =`', "import later = require('%s');"],
    ['a re-export', "export { Workbook as Other } from '%s';"],
  ])(
    'moves nothing of a file that also reaches the package by %s',
    (_what, line) => {
      // Moving the `import` half and leaving the other would leave the
      // file importing `@xcelljs/core` and `@xcelljs/compat` at once, with
      // nothing said about the workbook on the other side.
      const done = rewriteNative(
        `import ExcelJS from '${FROM}';\n` +
          `const a = new ExcelJS.Workbook();\n` +
          `a.addWorksheet('T');\n` +
          `${line.replace('%s', FROM)}\n`,
      );
      // The path step's work stands: the file is whole on compat, and
      // the native step moved nothing of it.
      expect(done.code).toBe(
        `import ExcelJS from '${TO}';\n` +
          `const a = new ExcelJS.Workbook();\n` +
          `a.addWorksheet('T');\n` +
          `${line.replace('%s', TO)}\n`,
      );
      expect(done.notes.map((one) => one.kind)).toContain('besides');
    },
  );

  it.each([
    ['a dynamic', "const later = await import('%s/dist/exceljs.js');"],
    ['a static', "import later from '%s/dist/exceljs.js';"],
  ])(
    'moves nothing of a file that also takes %s path inside the package',
    (_what, line) => {
      // The path step cannot rewrite a path inside the package, so
      // moving the `import` around it would leave the file holding
      // `@xcelljs/core` and `exceljs` itself at the same time.
      const given =
        `import ExcelJS from '${FROM}';\n` +
        `const a = new ExcelJS.Workbook();\n` +
        `a.addWorksheet('T');\n` +
        `${line.replace('%s', FROM)}\n`;
      const done = rewriteNative(given);
      expect(done.code).toBe(
        `import ExcelJS from '${TO}';\n` +
          `const a = new ExcelJS.Workbook();\n` +
          `a.addWorksheet('T');\n` +
          `${line.replace('%s', FROM)}\n`,
      );
      expect(done.notes.map((one) => one.kind)).toContain('besides');
    },
  );

  it('counts a path inside compat as a way in too', () => {
    // A file already on compat may name a path inside it.
    const done = rewriteNative(
      `import ExcelJS from '${TO}';\n` +
        `const a = new ExcelJS.Workbook();\n` +
        `a.addWorksheet('T');\n` +
        `const later = require('${TO}/dist/index.js');\n`,
    );
    expect(done.changed).toBe(0);
    expect(done.notes.map((one) => one.kind)).toContain('besides');
  });

  it.each([
    ['type', "let b: import('%s/dist/exceljs.js').Workbook | undefined;"],
    [
      'JSDoc type',
      "/** @type {import('%s/dist/exceljs.js').Workbook} */\nlet b;",
    ],
  ])(
    'moves nothing of a file whose %s reaches inside the package',
    (_what, line) => {
      // The values would move to `@xcelljs/core` and the type would be left
      // pointing into `exceljs` — TS2307 the moment `exceljs` goes.
      const tail = line.replace('%s', FROM);
      const done = rewriteNative(
        `import ExcelJS from '${FROM}';\n` +
          `const a = new ExcelJS.Workbook();\n` +
          `a.addWorksheet('T');\n` +
          `${tail}\n`,
      );
      expect(done.code).toBe(
        `import ExcelJS from '${TO}';\n` +
          `const a = new ExcelJS.Workbook();\n` +
          `a.addWorksheet('T');\n` +
          `${tail}\n`,
      );
      expect(done.notes.map((one) => one.kind)).toContain('imported');
    },
  );

  it('still names the other places it cannot follow in the same run', () => {
    // Blocking the move is not a reason to go quiet: the user who
    // fixes the dynamic import should not have to run this again to
    // hear about the call it cannot move either.
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `const a = new ExcelJS.Workbook();\n` +
        `a.addWorksheet('T');\n` +
        `const n = a.worksheets.length;\n` +
        `const later = await import('${FROM}');\n`,
    );
    expect(done.notes.map((one) => one.kind)).toEqual(['besides', 'uncovered']);
  });

  it('says nothing about the imports it reads itself', () => {
    // The entry's own `from '…'` strings are the way in this mode does
    // read, so finding them again must not block the move.
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `import type { Workbook } from '${FROM}';\n` +
        `const a = new ExcelJS.Workbook();\n`,
    );
    expect(done.notes.map((note) => note.kind)).not.toContain('besides');
  });

  it('refuses a name it is following that is bound again', () => {
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `const wb = new Workbook();\n`,
      ),
    ).toEqual(['shadowed wb']);
  });

  it('takes only the call shape the native one answers to', () => {
    // The native `sheet` takes a name. ExcelJS also takes an id, and
    // `addWorksheet` an options object, but the count is what can be
    // seen from here, so a second argument is enough to stop.
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `wb.addWorksheet('S', { properties: {} });\n`,
      ),
    ).toEqual(['uncovered Workbook.addWorksheet']);
  });

  it('moves the workbook part only for the call that goes through it', () => {
    expect(
      said(
        `import { Workbook } from '${FROM}';\n` +
          `const wb = new Workbook();\n` +
          `await wb.xlsx.load(bytes);\n`,
      ),
    ).toEqual(['uncovered Workbook.xlsx.load']);
  });

  it('has nothing left to do with what it wrote', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook();\n` +
      `wb.addWorksheet('S');\n`;
    const once = rewriteNative(given);
    const again = rewriteNative(once.code);
    expect(once.changed).toBeGreaterThan(0);
    // Its own answer back in: nothing of the package is left to find.
    expect(again.changed).toBe(0);
    expect(again.code).toBe(once.code);
    expect(again.notes).toEqual([]);
    // And the same input twice gives the same answer.
    expect(rewriteNative(given).code).toBe(once.code);
  });

  it('leaves a file that never makes a workbook of its own', () => {
    for (const given of [
      // No import of the package at all.
      `const wb = 1;\n`,
      // Another package's import comes first.
      `import { join } from 'node:path';\nconst a = join('a');\n`,
    ]) {
      const done = rewriteNative(given);
      expect(done.code).toBe(given);
      expect(done.changed).toBe(0);
      expect(done.notes).toEqual([]);
    }
    // Named but never made into anything: the first step still moves
    // the path, and the second finds nothing of its own to do.
    for (const given of [
      `import { Workbook } from '${FROM}';\nexport type { Workbook };\n`,
      `import '${FROM}';\n`,
    ]) {
      const done = rewriteNative(given);
      expect(done.code).toBe(given.replace(FROM, TO));
      expect(done.notes).toEqual([]);
    }
  });

  it('leaves a call on something it is not following', () => {
    const given =
      `import { Workbook } from '${FROM}';\n` +
      `const wb = new Workbook();\n` +
      `other.mergeCells('A1:B2');\n` +
      `plain();\n`;
    expect(rewriteNative(given).notes).toEqual([]);
    expect(rewriteNative(given).code).toContain(`from '${NATIVE}'`);
  });

  it('gives a name nothing where what made it is not followed', () => {
    const given =
      `import { Workbook } from '${FROM}';\n` +
      `const wb = new Workbook();\n` +
      `const n = elsewhere();\n` +
      `wb.addWorksheet('S');\n`;
    expect(rewriteNative(given).notes).toEqual([]);
    expect(rewriteNative(given).code).toContain(`addSheet('S')`);
  });
});

describe('a workbook this mode must not move half of', () => {
  it('reads through brackets to the workbook they hold', () => {
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `const wb = (new ExcelJS.Workbook());\n` +
        `wb.addWorksheet('S');\n`,
    );
    expect(done.notes).toEqual([]);
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\n` +
        `const wb = (new Workbook());\n` +
        `wb.addSheet('S');\n`,
    );
  });

  it.each([
    [
      'handed back out of a function',
      `function make() {\n  return new ExcelJS.Workbook();\n}\nmake().addWorksheet('S');\n`,
    ],
    ['dropped into a call', `use(new ExcelJS.Workbook());\n`],
    ['hung on something else', `holder.wb = new ExcelJS.Workbook();\n`],
  ])('will not move a workbook no name here takes up: %s', (_what, body) => {
    const given = `import ExcelJS from '${FROM}';\n` + body;
    const done = rewriteNative(given);
    // The `new` on its own would become the core's, and every call on
    // the workbook it makes would be left speaking ExcelJS.
    expect(done.code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['unfollowed new ExcelJS.Workbook()']);
  });

  it('will not hand a moved workbook to another file', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `export const wb = new ExcelJS.Workbook();\n` +
      `wb.addWorksheet('S');\n`;
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['unfollowed wb']);
  });

  it.each([
    ['one of its own', `const Workbook = 1;\nconsole.log(Workbook);\n`],
    [
      'one an earlier run wrote',
      `import { Workbook } from '${NATIVE}';\nnew Workbook();\n`,
    ],
  ])('will not write a `Workbook` over %s', (_what, body) => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      body +
      `const wb = new ExcelJS.Workbook();\n` +
      `wb.addWorksheet('S');\n`;
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['taken Workbook']);
  });

  it('runs over its own output without changing it again', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `import X from '${FROM}';\n` +
      `const a = new ExcelJS.Workbook();\n` +
      `a.addWorksheet('S');\n` +
      `const b = new X.Workbook();\n` +
      `b.addWorksheet('T');\n`;
    // Both imports are read, so the whole file goes in one run and
    // the second line goes with it. Reading only the first once left
    // half the file on compat, and a second run then wrote a second
    // `Workbook` import beside the one already there.
    const once = rewriteNative(given);
    expect(once.code).toBe(
      `import { Workbook } from '${NATIVE}';\n` +
        `const a = new Workbook();\n` +
        `a.addSheet('S');\n` +
        `const b = new Workbook();\n` +
        `b.addSheet('T');\n`,
    );
    const twice = rewriteNative(once.code);
    expect(twice.code).toBe(once.code);
    expect(twice.changed).toBe(0);
  });

  it('leaves a `new Workbook()` that was given something', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook({ views: [] });\n` +
      `wb.addWorksheet('S');\n`;
    // ExcelJS takes options here; the core takes the document the
    // workbook is built on. Passing the one as the other makes a
    // workbook out of the options.
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['uncovered new Workbook(\u2026)']);
  });

  it('leaves a type written in a comment pointing at something', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `/** @type {ExcelJS.Workbook} */\n` +
      `const wb = new ExcelJS.Workbook();\n` +
      `wb.addWorksheet('S');\n`;
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['imported ExcelJS']);
  });

  it.each([
    ['a parameter', `export function f(wb: Workbook) {\n  return wb;\n}\n`],
    [
      'a name of the file',
      `declare const wb: Workbook;\nwb.addWorksheet('S');\n`,
    ],
  ])('says it does not follow a workbook it only names: %s', (_what, body) => {
    const given = `import { Workbook } from '${FROM}';\n` + body;
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['unfollowed wb']);
  });

  it('reads the package name off a type written out in full', () => {
    const given =
      `import * as X from '${FROM}';\n` +
      `export function f(wb: X.Workbook) {\n  return wb;\n}\n`;
    expect(said(given)).toEqual(['unfollowed wb']);
  });

  it.each([
    ['one of nobody', `export function f(n: number) {\n  return n;\n}\n`],
    ['one of the package that is no workbook', `let v: X.ValueType;\n`],
    ['one spelled deeper than the package goes', `let v: X.Y.Workbook;\n`],
    ['one named in no package', `let v: Other.Workbook;\n`],
  ])('passes over a type that is %s', (_what, body) => {
    const given =
      `import * as X from '${FROM}';\n` +
      body +
      `const wb = new X.Workbook();\n` +
      `wb.addWorksheet('S');\n`;
    // The one thing a type in the way must not do is stop a file that
    // has nothing to do with it.
    expect(said(given)).not.toContain('unfollowed v');
  });

  it('moves a `new` with no brackets, and a name handed out in pieces', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook;\n` +
      `export const { x } = other();\n` +
      `wb.addWorksheet('S');\n`;
    const done = rewriteNative(given);
    // Nothing is in the `new`, written this way as much as the other,
    // and what goes out is nothing of the package's.
    expect(done.notes).toEqual([]);
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\n` +
        `const wb = new Workbook;\n` +
        `export const { x } = other();\n` +
        `wb.addSheet('S');\n`,
    );
  });

  it('reads through the `!` that only says a sheet is there', () => {
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `const wb = new ExcelJS.Workbook();\n` +
        `const ws = wb.getWorksheet('S')!;\n` +
        `ws.getCell('A1');\n`,
    );
    // Followed through the `!`, the sheet's own call is then weighed —
    // and `getCell` is not one this mode moves.
    expect(done.notes.map((one) => one.kind)).toEqual(['uncovered']);
  });

  it.each([
    [
      'handed to someone else',
      `helper(wb.addWorksheet('S'));\n`,
      `unfollowed wb.addWorksheet('S')`,
    ],
    [
      'handed back out',
      `export function g() {\n  return wb.addWorksheet('S');\n}\n`,
      `unfollowed wb.addWorksheet('S')`,
    ],
    [
      'taken apart on the way out',
      `const { a } = wb.addWorksheet('S');\n`,
      `unfollowed wb.addWorksheet('S')`,
    ],
    [
      'picked between two',
      `const ws = x ? wb.addWorksheet('A') : wb.addWorksheet('B');\n`,
      `unfollowed wb.addWorksheet('A')`,
    ],
  ])('will not move a sheet it loses sight of: %s', (_what, body, first) => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook();\n` +
      body;
    // The sheet is used wherever it lands, and this mode cannot read
    // that place. Moving the call alone would leave those uses behind.
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)[0]).toBe(first);
  });

  it.each([
    ['written out', `const wb: import('${FROM}').Workbook = new Workbook();\n`],
    [
      'written in a comment',
      `/** @type {import('${FROM}').Workbook} */\nconst wb = new Workbook();\n`,
    ],
  ])('leaves a type that reaches the package itself: %s', (_what, body) => {
    const given = `import { Workbook } from '${FROM}';\n` + body;
    // It names no local, so taking the import away leaves it pointing
    // at compat while the value under it is the core's.
    expect(rewriteNative(given).code).toBe(given.replaceAll(FROM, TO));
    expect(said(given)).toEqual([`imported import('${TO}').Workbook`]);
  });

  it.each([
    [
      'a function expression',
      `const build = function Workbook() {\n  const wb = new ExcelJS.Workbook();\n  wb.addWorksheet('S');\n};\n`,
    ],
    [
      'a class expression',
      `const C = class Workbook {\n  m() {\n    const wb = new ExcelJS.Workbook();\n    wb.addWorksheet('S');\n  }\n};\n`,
    ],
  ])('will not write a `Workbook` over one %s names itself', (_what, body) => {
    const given = `import ExcelJS from '${FROM}';\n` + body;
    // The name is bound inside its own body, which is where the `new`
    // is: moved, it would call the thing it sits in.
    expect(rewriteNative(given).code).toBe(given.replace(FROM, TO));
    expect(said(given)).toEqual(['taken Workbook']);
  });

  it('says everything it cannot move however often the import is written', () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `import X from '${FROM}';\n` +
      `const a = new ExcelJS.Workbook();\n` +
      `a.addWorksheet('S');\n` +
      `const b = new X.Workbook();\n` +
      `b.addWorksheet('T').getCell('A1');\n`;
    // The second import's workbook was once followed by nobody, so
    // its `getCell` went by in silence and the file came out half on
    // `@xcelljs/core` and half on compat.
    expect(rewriteNative(given).code).toBe(given.replaceAll(FROM, TO));
    expect(said(given)).toEqual([
      'uncovered Worksheet.getCell',
      `unfollowed b.addWorksheet('T')`,
    ]);
  });

  it('takes the last import away with nothing after it', () => {
    const done = rewriteNative(
      `import ExcelJS from '${FROM}';\n` +
        `new ExcelJS.Workbook();\n` +
        `import X from '${FROM}';`,
    );
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\nnew Workbook();\n`,
    );
  });

  it('keeps two statements apart where the import was holding them', () => {
    const done = rewriteNative(
      `import ExcelJS from '${FROM}'\n` +
        `const a = new ExcelJS.Workbook()\n` +
        `a.addWorksheet('S')\n` +
        `import X from '${FROM}'\n` +
        `(() => 42)()\n`,
    );
    // Written without semicolons, the line above and the line below
    // read as one call the moment the import between them goes.
    expect(done.code).toBe(
      `import { Workbook } from '${NATIVE}';\n` +
        `const a = new Workbook()\n` +
        `a.addSheet('S')\n` +
        `;\n` +
        `(() => 42)()\n`,
    );
  });
});
