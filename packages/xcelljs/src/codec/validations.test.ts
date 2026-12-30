import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import { cpuMillis } from '../testing/cpu';
import { WriteError } from '../util/errors';
import { NS_MAIN, Spelling } from './namespace';
import { Scope } from './scope';
import {
  MAX_VALIDATIONS,
  type ValidationRule,
  Validations,
} from './validations';

const ns = Spelling.DEFAULT;
const r = (text: string) => parseRange(text)!;
const rule: ValidationRule = {
  type: 'whole',
  operator: 'greaterThan',
  formula1: '0',
  allowBlank: true,
  showDropDown: false,
  showInputMessage: true,
  showErrorMessage: true,
  errorStyle: 'stop',
};
const FILE =
  '<dataValidations count="2" xmlns:z="urn:z">' +
  '<dataValidation type="list" allowBlank="1" showDropDown="1" sqref="A1:A10 C1" xr:uid="{1}"><formula1>"a,b"</formula1></dataValidation>' +
  '<z:x/>' +
  '<dataValidation type="odd" operator="odd" errorStyle="warning" prompt="P" sqref="E5"><formula1>1 &lt; 2</formula1><formula2>3</formula2></dataValidation>' +
  '</dataValidations>';

describe('Validations', () => {
  it('reads rules and keeps their markup', () => {
    const table = new Validations(FILE, ns);
    expect(table.size).toBe(2);
    expect(table.list()).toEqual([
      {
        ranges: ['A1:A10', 'C1'],
        rule: {
          type: 'list',
          operator: 'between',
          formula1: '"a,b"',
          allowBlank: true,
          showDropDown: true,
          showInputMessage: false,
          showErrorMessage: false,
          errorStyle: 'stop',
        },
      },
      {
        ranges: ['E5'],
        rule: {
          type: 'any', // unknown values read as defaults
          operator: 'between',
          formula1: '1 < 2',
          formula2: '3',
          allowBlank: false,
          showDropDown: false,
          showInputMessage: false,
          showErrorMessage: false,
          errorStyle: 'warning',
          prompt: 'P',
        },
      },
    ]);
    expect(table.at(5, 1)!.type).toBe('list');
    expect(table.at(1, 3)!.type).toBe('list');
    expect(table.at(1, 2)).toBeUndefined();
    expect(table.isModified).toBe(false);
    expect(table.body(Scope.of(ns)).xml).toBe(
      FILE.replace(/^<dataValidations[^>]*>/, '').replace(
        '</dataValidations>',
        '',
      ),
    );
    expect(new Validations(undefined, ns).size).toBe(0);
  });

  it('adds rules, refusing overlaps', () => {
    const table = new Validations(FILE, ns);
    table.add([r('B1:B5'), r('D1')], rule);
    expect(table.isModified).toBe(true);
    expect(() => table.add([r('A5:B5')], rule)).toThrow(
      new WriteError(
        'cannot add a data validation over A5:B5: it overlaps the data validation over A1:A10',
      ),
    );
    expect(() => table.add([r('F1:F5'), r('F5:G5')], rule)).toThrow(
      /over F5:G5: it overlaps F1:F5/,
    );
    expect(table.body(Scope.of(new Spelling('x', false, 'r'))).xml).toContain(
      '<x:dataValidation type="whole" operator="greaterThan" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B1:B5 D1"><x:formula1>0</x:formula1></x:dataValidation>',
    );
  });

  it('writes every attribute, and a rule without formulas', () => {
    const table = new Validations(undefined, ns);
    table.add([r('A1')], {
      type: 'any',
      operator: 'between',
      allowBlank: false,
      showDropDown: true,
      showInputMessage: false,
      showErrorMessage: false,
      errorStyle: 'information',
      errorTitle: 'T',
      error: 'E & F',
      promptTitle: 'PT',
      prompt: 'P',
    });
    table.add([r('B1')], { ...rule, operator: 'between', formula2: '9' });
    const hidden = Scope.of(ns).enter([{ name: 'xmlns', value: 'urn:other' }]);
    expect(table.body(hidden).xml).toBe(
      `<dataValidation xmlns="${NS_MAIN}" errorStyle="information" showDropDown="1" errorTitle="T" error="E &amp; F" promptTitle="PT" prompt="P" sqref="A1"/>` +
        `<dataValidation xmlns="${NS_MAIN}" type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B1"><formula1>0</formula1><formula2>9</formula2></dataValidation>`,
    );
  });

  it('replaces a rule, or leaves every one of them as it was', () => {
    const table = new Validations(FILE, ns);
    table.replace([r('A1')], rule);
    expect(table.at(1, 1)).toEqual(rule);
    // The rest of the old element is still the file's own.
    expect(table.body(Scope.of(ns)).xml).toContain(
      '<dataValidation type="list" allowBlank="1" showDropDown="1" sqref="A2:A10 C1" xr:uid="{1}"><formula1>"a,b"</formula1></dataValidation>',
    );

    const full = new Validations(FILE, ns);
    for (let row = 1; row <= MAX_VALIDATIONS - 2; row++)
      full.add([r(`E${row + 10}`)], rule);
    expect(full.size).toBe(MAX_VALIDATIONS);
    // Taking A1 out of A1:A10 C1 makes one element more, and there is no
    // room for it: nothing moves, markup and all.
    expect(() => full.replace([r('A1')], rule)).toThrow(WriteError);
    expect(full.size).toBe(MAX_VALIDATIONS);
    expect(full.at(1, 1)).toMatchObject({ type: 'list' });
    expect(full.body(Scope.of(ns)).xml).toContain(
      '<dataValidation type="list" allowBlank="1" showDropDown="1" sqref="A1:A10 C1" xr:uid="{1}"><formula1>"a,b"</formula1></dataValidation>',
    );
    // The element xcelljs only passes through is still there too.
    expect(full.body(Scope.of(ns)).xml).toContain('<z:x/>');
  });

  it('removes validation from cells, shrinking rules', () => {
    const table = new Validations(FILE, ns);
    expect(table.remove(r('Z1'))).toBe(false);
    expect(table.isModified).toBe(false);
    expect(table.remove(r('A3:C1'))).toBe(true);
    expect(table.list()[0]!.ranges).toEqual(['A4:A10']);
    // The original element keeps everything but its sqref.
    expect(table.body(Scope.of(ns)).xml).toContain(
      '<dataValidation type="list" allowBlank="1" showDropDown="1" sqref="A4:A10" xr:uid="{1}"><formula1>"a,b"</formula1></dataValidation>',
    );
    table.add([r('A1:A3')], rule); // the cells are free again
    expect(table.remove(r('E5'))).toBe(true);
    expect(table.size).toBe(2);
    expect(table.at(5, 5)).toBeUndefined();
  });

  it('shrinks a rule whose attribute values hold >', () => {
    const table = new Validations(
      '<dataValidations><dataValidation type="whole" operator="greaterThan" prompt="n &gt; 0" error=\'n > 0\' sqref="A1:A9"><formula1>0</formula1></dataValidation></dataValidations>',
      ns,
    );
    table.remove(r('A1:A2'));
    const body = table.body(Scope.of(ns)).xml;
    expect(body).toBe(
      '<dataValidation type="whole" operator="greaterThan" prompt="n &gt; 0" error=\'n > 0\' sqref="A3:A9"><formula1>0</formula1></dataValidation>',
    );
    expect(
      new Validations(
        `<dataValidations>${body}</dataValidations>`,
        ns,
      ).list()[0]!.rule.error,
    ).toBe('n > 0');
  });

  it('checks a rule’s own ranges through an index', () => {
    const start = cpuMillis();
    const table = new Validations(undefined, ns);
    const ranges = [];
    for (let i = 0; i < 40_000; i++)
      ranges.push({
        top: i + 1,
        left: (i % 7) + 1,
        bottom: i + 1,
        right: (i % 7) + 1,
      });
    table.add(ranges, rule);
    // CPU milliseconds (`cpuMillis`). Checking each of a rule's ranges
    // against its others is what the index is here to avoid.
    expect(cpuMillis() - start).toBeLessThan(1500);
    expect(() =>
      new Validations(undefined, ns).add(
        [r('A1:B2'), r('C1'), r('B2:C3')],
        rule,
      ),
    ).toThrow(/over B2:C3: it overlaps A1:B2/);
  });

  it('stays fast when the rule of each cell is set in turn', () => {
    const start = cpuMillis();
    const table = new Validations(undefined, ns);
    const other = { ...rule, formula1: '1' };
    for (let row = 1; row <= 20_000; row++)
      table.replace([{ top: row, left: 2, bottom: row, right: 2 }], rule);
    // And over again, and into the middle of one rule over many cells.
    table.add([r('D1:D20000')], rule);
    for (let row = 2; row <= 20_000; row += 2)
      for (const left of [2, 4])
        table.replace([{ top: row, left, bottom: row, right: left }], other);
    expect(table.size).toBe(20_000 + 1 + 10_000);
    expect(table.at(9, 4)).toBe(rule);
    expect(table.at(10, 4)).toBe(other);
    // CPU milliseconds (`cpuMillis`). Taking every rule down to put it back
    // if need be, once for each cell, is 20,000 × 20,000 of them.
    expect(cpuMillis() - start).toBeLessThan(4000);
  });

  it('refuses to remove the last rule when that would drop other elements', () => {
    const table = new Validations(
      '<dataValidations><dataValidation sqref="A1"/><z:x xmlns:z="urn:z"/></dataValidations>',
      ns,
    );
    expect(() => table.remove(r('A1'))).toThrow(/would remove the last rule/);
    expect(table.at(1, 1)).toBeDefined(); // nothing changed
    const plain = new Validations(
      '<dataValidations><dataValidation sqref="A1 bad"/></dataValidations>',
      ns,
    );
    expect(plain.list()[0]!.ranges).toEqual(['A1', 'bad']);
    const odd = new Validations(
      '<dataValidations><dataValidation/><dataValidation sqref=" B2 "/></dataValidations>',
      ns,
    );
    expect(odd.list().map((v) => v.ranges)).toEqual([[], ['B2']]);
    expect(plain.remove(r('A1'))).toBe(true);
    expect(plain.size).toBe(0);
  });

  it('stays fast with a rule per row', () => {
    const start = cpuMillis();
    const table = new Validations(undefined, ns);
    for (let row = 1; row <= 20_000; row++)
      table.add([{ top: row, left: 2, bottom: row, right: 4 }], rule);
    for (let row = 1; row <= 20_000; row += 2)
      table.remove({ top: row, left: 3, bottom: row, right: 3 });
    expect(table.size).toBe(20_000);
    // CPU milliseconds (`cpuMillis`). One rule per row, each removal
    // walking them all, is 20,000 × 10,000 comparisons.
    expect(cpuMillis() - start).toBeLessThan(3000);
  });
});

describe('a rule over many ranges', () => {
  const many = (count: number) => {
    const table = new Validations(undefined, ns);
    const ranges = Array.from({ length: count }, (_, i) => r(`A${i * 2 + 1}`));
    table.add(ranges, rule);
    return table;
  };

  it('keeps the rest in order when some are cut', () => {
    const table = new Validations(undefined, ns);
    table.add([r('A1:A3'), r('C1'), r('B1:B9'), r('D1:D2')], rule);
    expect(table.remove(r('A2:C2'))).toBe(true);
    expect(table.list()[0]!.ranges).toEqual([
      'A1',
      'A3',
      'C1',
      'B1',
      'B3:B9',
      'D1:D2',
    ]);
    expect(table.at(2, 2)).toBeUndefined();
    expect(table.at(3, 2)).toBe(rule);
  });

  it('loses them all at once fast', () => {
    const table = many(100_000);
    const start = cpuMillis();
    expect(table.remove(r('A1:A200000'))).toBe(true);
    expect(table.size).toBe(0);
    // CPU milliseconds (`cpuMillis`). Looking each of them up in the list
    // is 100,000 × 50,000 comparisons.
    expect(cpuMillis() - start).toBeLessThan(2000);
  });
});

describe('what is written for rules on cells side by side', () => {
  const written = (table: Validations) => {
    const { xml, count } = table.body(Scope.of(ns));
    const back = new Validations(
      `<dataValidations>${xml}</dataValidations>`,
      ns,
    );
    expect(back.size).toBe(count);
    return back;
  };
  const over = (table: Validations) =>
    table.list().map(({ ranges }) => ranges.join(' '));

  it('is one element where they say the same', () => {
    const table = new Validations(undefined, ns);
    const other = { ...rule, prompt: 'P' };
    for (const cell of ['B2', 'C2', 'E2', 'B3', 'C3', 'E3', 'B4', 'C4', 'E5'])
      table.add([r(cell)], { ...rule });
    table.add([r('D2')], other);
    table.add([r('B5')], other);
    // What is held stays as it was given; only the file says it shorter.
    expect(table.size).toBe(11);
    const back = written(table);
    expect(over(back)).toEqual(['B2:C4', 'E2:E3', 'E5', 'D2', 'B5']);
    expect(table.size).toBe(11);
    for (let row = 1; row <= 6; row++)
      for (let col = 1; col <= 6; col++)
        expect(back.at(row, col)).toEqual(table.at(row, col));
  });

  it('is an element each where a formula may count from its cell', () => {
    for (const formula1 of [
      'A2>0',
      '$A2',
      'A$2',
      'A:A',
      'S!B7',
      // What reads A1 here is not all told by its own reference, and a name
      // may be written to count from the cell using it.
      'SUM(A1:EndCell)>0',
      'SUM(S!A1:S!$A$5)>0',
      'A1:S!$A$5',
      'G2>S!$B$7',
      'Choices',
      'TODAY()',
    ]) {
      const table = new Validations(undefined, ns);
      for (const cell of ['B2', 'B3'])
        table.add([r(cell)], { ...rule, type: 'custom', formula1 });
      expect(over(written(table)), formula1).toEqual(['B2', 'B3']);
    }
    for (const formula1 of ['$A$2:$A$9', '"a,b"', '10', 'S!$B$7']) {
      const table = new Validations(undefined, ns);
      for (const cell of ['B2', 'B3'])
        table.add([r(cell)], { ...rule, type: 'custom', formula1 });
      const back = written(table);
      expect(over(back), formula1).toEqual(['B2:B3']);
      // Any cell can be taken out of it, as it could before.
      expect(back.remove(r('B2'))).toBe(true);
      expect(over(back), formula1).toEqual(['B3']);
    }
  });

  it('leaves the file’s own elements, and lists of ranges, as they are', () => {
    const table = new Validations(
      '<dataValidations><dataValidation type="whole" operator="greaterThan" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1"><formula1>0</formula1></dataValidation></dataValidations>',
      ns,
    );
    expect(table.at(1, 1)).toEqual(rule);
    table.add([r('A2')], rule);
    table.add([r('A3')], rule);
    table.add([r('A4'), r('A6')], rule);
    expect(over(written(table))).toEqual(['A1', 'A2:A3', 'A4 A6']);
  });

  it('is written fast', () => {
    const table = new Validations(undefined, ns);
    for (let row = 1; row <= 10_000; row++)
      for (let col = 1; col <= 5; col++)
        table.add([{ top: row, left: col, bottom: row, right: col }], {
          ...rule,
          formula1: String(col),
        });
    const start = cpuMillis();
    expect(table.body(Scope.of(ns)).count).toBe(5);
    // CPU milliseconds (`cpuMillis`), with 50,000 rules to go through.
    expect(cpuMillis() - start).toBeLessThan(2000);
  });
});

describe('relative formulas', () => {
  const custom = { ...rule, type: 'custom' as const, formula1: 'ISEVEN(G2)' };

  it('refuses a removal that would move the rule’s top-left cell', () => {
    const table = new Validations(undefined, ns);
    table.add([r('G2:G50')], custom);
    expect(() => table.remove(r('G2:G5'))).toThrow(
      /formulas relative to its top-left cell/,
    );
    expect(() => table.remove(r('F1:G2'))).toThrow(/relative/);
    expect(table.list()[0]!.ranges).toEqual(['G2:G50']); // unchanged
    expect(table.at(3, 7)).toBe(custom); // still indexed
    expect(table.remove(r('G10:G20'))).toBe(true); // the corner stays
    expect(table.list()[0]!.ranges).toEqual(['G2:G9', 'G21:G50']);
    expect(table.remove(r('A1:Z100'))).toBe(true); // the whole rule goes
    expect(table.size).toBe(0);
  });

  it('also guards the bounding corner of several ranges', () => {
    const table = new Validations(undefined, ns);
    table.add([r('C5:C9'), r('A1:A3')], custom);
    expect(() => table.remove(r('A1'))).toThrow(/relative/);
  });

  it('lets rules without relative references shrink anywhere', () => {
    const table = new Validations(undefined, ns);
    const formulas = [
      '10',
      '-1.5E3',
      '.5',
      '"a,""b"""',
      '$H$1:$H$9',
      "'My Sheet'!$A$1",
      'Data!$B$2:$C$3',
    ];
    formulas.forEach((formula1, i) =>
      table.add([{ top: 1, left: i + 1, bottom: 9, right: i + 1 }], {
        ...rule,
        type: 'list',
        formula1,
      }),
    );
    expect(table.remove(r('A1:G1'))).toBe(true);
    for (const relative of [
      'A1',
      '$A1',
      'H1:H9',
      'TODAY()',
      'Sheet!A1',
      'G2>Data!$B$2',
      'A1:Data!$B$2',
    ])
      expect(() => {
        const t = new Validations(undefined, ns);
        t.add([r('A1:A9')], { ...rule, formula1: relative, formula2: '1' });
        t.remove(r('A1'));
      }).toThrow(/relative/);
  });
});

describe('following row edits', () => {
  const scope = { sheet: 'S', own: true, order: ['S', 'T'] };
  const insert = { axis: 'row', at: 3, count: 2 } as const;
  const remove = { axis: 'row', at: 4, count: -2 } as const;

  it('moves read rules, rewriting only their sqref and formulas', () => {
    const table = new Validations(
      '<x:dataValidations xmlns:x="' +
        NS_MAIN +
        '" xmlns:xr="urn:xr" count="2">' +
        '<x:dataValidation type="custom" sqref="B2:B6" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}" xmlns:c="urn:c" c:uid="{C}"><x:formula1>A5&gt;"a&amp;b"</x:formula1><x:formula2/></x:dataValidation>' +
        '<x:dataValidation type="list" sqref="C1"><x:formula1>$A$1:$A$9</x:formula1></x:dataValidation>' +
        '</x:dataValidations>',
      ns,
    );
    expect(table.checkShift(remove, scope)).toBeUndefined();
    table.shift(remove, scope);
    expect(table.isModified).toBe(true);
    // B2 read A5, deleted; B3 reads A6, now A4; B4 (was B6) reads A9, now A7.
    expect(table.list().map((v) => [v.ranges, v.rule.formula1])).toEqual([
      [['B2'], '#REF!>"a&b"'],
      [['B3'], 'A4>"a&b"'],
      [['B4'], 'A7>"a&b"'],
      [['C1'], '$A$1:$A$7'],
    ]);
    const body = table.body(Scope.of(ns)).xml;
    expect(body).toBe(
      '<x:dataValidation type="custom" sqref="B2" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}" xmlns:c="urn:c" c:uid="{C}"><x:formula1>#REF!&gt;"a&amp;b"</x:formula1><x:formula2/></x:dataValidation>' +
        // The copies drop the revision id and keep a uid of another namespace.
        '<x:dataValidation type="custom" sqref="B3" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="{C}"><x:formula1>A4&gt;"a&amp;b"</x:formula1><x:formula2/></x:dataValidation>' +
        '<x:dataValidation type="custom" sqref="B4" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="{C}"><x:formula1>A7&gt;"a&amp;b"</x:formula1><x:formula2/></x:dataValidation>' +
        '<x:dataValidation type="list" sqref="C1"><x:formula1>$A$1:$A$7</x:formula1></x:dataValidation>',
    );
    expect(table.at(4, 2)?.formula1).toBe('A7>"a&b"');
    // Shrunk later, a moved rule keeps its new formulas.
    table.add([r('C5:C6')], rule);
    table.remove(r('C6'));
    expect(table.body(Scope.of(ns)).xml).toContain(
      '<x:dataValidation type="list" sqref="C1"><x:formula1>$A$1:$A$7',
    );
  });

  it('rewrites the formulas it is given a map for, and nothing else', () => {
    const table = new Validations(FILE, ns);
    // What it says before anything is changed, past the element that is
    // no rule at all.
    expect([...table.formulas()]).toEqual(['"a,b"', '1 < 2', '3']);
    // What renaming a sheet gives it: the formulas naming that sheet
    // come back saying the new name, the rest come back as they were.
    table.mapFormulas((formula) =>
      formula.replace(/\bData\b/g, 'Sales').replace('3', 'Data!A1'),
    );
    const written = table.body(Scope.of(ns)).xml;
    // The element that is not a rule at all is kept as it was read.
    expect(written).toContain('<z:x/>');
    expect(written).toContain('<formula1>"a,b"</formula1>');
    expect(written).toContain('<formula2>Data!A1</formula2>');
    // Only what changed is written again: the ranges stay as they are.
    expect(written).toContain('sqref="A1:A10 C1"');
    expect(written).toContain('sqref="E5"');
  });

  it('keeps an empty formula and moves rules added in memory', () => {
    const table = new Validations(
      '<dataValidations count="1"><dataValidation type="custom" sqref="A5"><formula1/><formula2>A5</formula2></dataValidation></dataValidations>',
      ns,
    );
    table.add([r('D4:D9')], { ...rule, formula1: 'D4>0' });
    table.shift(insert, scope);
    expect(table.body(Scope.of(ns)).xml).toBe(
      '<dataValidation type="custom" sqref="A7"><formula1/><formula2>A7</formula2></dataValidation>' +
        '<dataValidation type="whole" operator="greaterThan" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D6:D11"><formula1>D6&gt;0</formula1></dataValidation>',
    );
    // Rules whose cells all go are removed; nothing else changes.
    const gone = new Validations(
      '<dataValidations count="1"><dataValidation sqref="A4:A5"/></dataValidations>',
      ns,
    );
    gone.shift(remove, scope);
    expect(gone.size).toBe(0);
    const still = new Validations(FILE, ns);
    still.shift({ axis: 'row', at: 20, count: 1 }, scope);
    expect(still.isModified).toBe(false);
  });

  it('refuses what it cannot move', () => {
    const odd = new Validations(
      '<dataValidations count="1"><dataValidation sqref="A1 C:C"/></dataValidations>',
      ns,
    );
    expect(odd.checkShift(insert, scope)).toMatch(
      /ranges of a data validation \(A1 C:C\) cannot be read/,
    );
    const span = new Validations(undefined, ns);
    span.add([r('A1')], { ...rule, formula1: 'SUM(S:T!A1)' });
    expect(span.checkShift(insert, scope)).toMatch(/across sheets/);
    // The last rule going would drop the other children.
    const last = new Validations(
      '<dataValidations count="1"><dataValidation sqref="A4"/><z:x xmlns:z="urn:z"/></dataValidations>',
      ns,
    );
    expect(last.checkShift(remove, scope)).toMatch(/every data validation/);
    expect(last.checkShift(insert, scope)).toBeUndefined();
    // Markup inside a formula is read where the rule is written, not
    // only in the first rule of the part.
    const noted = new Validations(
      '<dataValidations count="2">' +
        '<dataValidation type="custom" sqref="A1"><formula1>A1&gt;0</formula1></dataValidation>' +
        '<dataValidation type="custom" sqref="A4"><formula1>A4<!-- why -->&gt;0</formula1></dataValidation>' +
        '</dataValidations>',
      ns,
    );
    expect(noted.checkShift(insert, scope)).toMatch(
      /a formula of the data validation over A4 holds elements/,
    );
    // Its own formula left alone, the comment is no obstacle.
    expect(
      noted.checkShift({ axis: 'row', at: 30, count: 1 }, scope),
    ).toBeUndefined();
  });
});
