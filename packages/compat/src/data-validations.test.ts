/**
 * A sheet's data validations through ExcelJS's own `ws.dataValidations`,
 * against what ExcelJS 4.4.0 answered for the same calls (measured
 * 2026-12-07).
 */
import { MAX_VALIDATIONS } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { MAX_VALIDATION_CELLS } from './data-validations';
import { Workbook } from './index';
import { cpuMillis } from './testing/cpu';
import { partOf } from './testing/package';

const LIST = { type: 'list' as const, formulae: ['"a,b"'] };
const WHOLE = {
  type: 'whole' as const,
  operator: 'between' as const,
  formulae: [1, 10],
};

function sheet() {
  return new Workbook().addWorksheet('S');
}

describe('a sheet’s data validations', () => {
  it('puts a rule on a cell or a range, and says what covers one', () => {
    const ws = sheet();
    // ExcelJS gives the rule back, and takes a range as readily as a
    // cell — though it only makes sense of the key when it writes.
    expect(ws.dataValidations.add('B2:C3', WHOLE)).toEqual(WHOLE);
    expect(ws.dataValidations.add('E1', LIST)).toEqual(LIST);
    expect([
      ws.dataValidations.find('B2'),
      ws.dataValidations.find('C3'),
      // Where ExcelJS answers only for the very key it was given,
      // compat answers for the rule that covers the cells.
      ws.dataValidations.find('B2:C3'),
      ws.dataValidations.find('B2:D3'),
      ws.dataValidations.find('Z9'),
    ]).toEqual([WHOLE, WHOLE, WHOLE, undefined, undefined]);
    // The cells say the same thing, which in ExcelJS they do not: there
    // `add('B2:C3', …)` leaves `getCell('B2').dataValidation` undefined.
    expect(ws.getCell('C3').dataValidation).toEqual(WHOLE);
    // A rule of nothing is no rule, as it is on a cell.
    expect(ws.dataValidations.add('E1', null)).toBeNull();
    expect(ws.getCell('E1').dataValidation).toBeUndefined();
    // The rule that is already there, put down again, writes nothing:
    // a rule counts its relative references from its range's top-left
    // cell, so splitting the range would move what a cell checks.
    const edits = ws.core.edits;
    ws.dataValidations.add('C3', WHOLE);
    expect([ws.core.edits, ws.core.dataValidations[0]?.ranges]).toEqual([
      edits,
      ['B2:C3'],
    ]);
  });

  it('takes a rule off the cells it is given', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:C3', LIST);
    ws.dataValidations.remove('C3');
    expect([
      ws.dataValidations.find('B2'),
      ws.dataValidations.find('C3'),
    ]).toEqual([LIST, undefined]);
    // Taking one off a cell that has none changes nothing.
    ws.dataValidations.remove('Z9');
    expect(ws.dataValidations.find('B2')).toEqual(LIST);
  });

  it('says the rules cell by cell, as ExcelJS holds them', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:C3', WHOLE);
    ws.dataValidations.add('E1', LIST);
    expect(Object.keys(ws.dataValidations.model)).toEqual([
      'B2',
      'C2',
      'B3',
      'C3',
      'E1',
    ]);
    expect(ws.dataValidations.model['C2']).toEqual(WHOLE);
  });

  it('will not lay out more cells than it says it will', () => {
    const ws = sheet();
    ws.dataValidations.add('A1:A1048576', LIST);
    expect(() => ws.dataValidations.model).toThrow(
      new RegExp(`more than ${MAX_VALIDATION_CELLS} cells`),
    );
    // Asking about one cell still costs nothing.
    expect(ws.dataValidations.find('A500')).toEqual(LIST);
  });

  it('makes a model the sheet’s rules, and writes nothing for its own', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:C3', WHOLE);
    const edits = ws.core.edits;
    // The model it just gave, put straight back, is no change at all.
    const gave = ws.dataValidations.model;
    ws.dataValidations.model = gave;
    expect(ws.core.edits).toBe(edits);
    expect(ws.core.dataValidations[0]?.ranges).toEqual(['B2:C3']);
    // Cells it has to write are written one by one, as the cell path
    // writes them: one `sqref` over both would move what a relative
    // reference counts from.
    ws.dataValidations.model = { A1: LIST, A2: LIST, D4: WHOLE };
    expect(
      ws.core.dataValidations.map((entry) => [entry.type, entry.ranges]),
    ).toEqual([
      ['list', ['A1']],
      ['list', ['A2']],
      ['whole', ['D4']],
    ]);
    // Everything the model leaves out is left without a rule.
    expect(ws.dataValidations.find('B2')).toBeUndefined();
    // Two rules again, but not the same two: written.
    ws.dataValidations.model = { A1: WHOLE, A2: WHOLE, D4: LIST };
    expect(ws.dataValidations.find('A1')).toEqual(WHOLE);
    // The same two rules over different cells: written. One cell more,
    // one cell fewer, and a cell somewhere else are all differences.
    ws.dataValidations.model = { A1: WHOLE, A2: WHOLE, A3: WHOLE, D4: LIST };
    expect(ws.dataValidations.find('A3')).toEqual(WHOLE);
    ws.dataValidations.model = { A1: WHOLE, A2: WHOLE, D4: LIST };
    expect(ws.dataValidations.find('A3')).toBeUndefined();
    ws.dataValidations.model = { A1: WHOLE, A9: WHOLE, D4: LIST };
    expect([
      ws.dataValidations.find('A2'),
      ws.dataValidations.find('A9'),
    ]).toEqual([undefined, WHOLE]);
    // As many rules, over as many cells, but another rule: written.
    ws.dataValidations.model = { A1: LIST };
    ws.dataValidations.model = { A1: WHOLE };
    expect(ws.dataValidations.find('A1')).toEqual(WHOLE);
    // As many rules over as many cells, but not the same cells.
    ws.dataValidations.model = { B1: WHOLE };
    expect([
      ws.dataValidations.find('A1'),
      ws.dataValidations.find('B1'),
    ]).toEqual([undefined, WHOLE]);
    // A key with no rule under it is passed over, as ExcelJS's writer
    // passes over one it was handed `null` for.
    ws.dataValidations.model = { C1: LIST, D1: null };
    expect([
      ws.dataValidations.find('C1'),
      ws.dataValidations.find('D1'),
    ]).toEqual([LIST, undefined]);
    ws.dataValidations.model = undefined;
    expect(ws.core.dataValidations).toEqual([]);
  });

  it('says no to what it cannot put a rule on', () => {
    const ws = sheet();
    const held = ws.dataValidations as unknown as {
      add: (...args: unknown[]) => unknown;
      find: (...args: unknown[]) => unknown;
      model: unknown;
    };
    for (const bad of ['nope', 'A0', '', 7])
      expect(() => held.find(bad)).toThrow(/a data validation goes on/);
    expect(() => {
      held.model = 7;
    }).toThrow(/must be an object/);
    // A rule the sheet would not take leaves the sheet as it was.
    ws.dataValidations.add('A1', LIST);
    expect(() => {
      ws.dataValidations.model = {
        A1: LIST,
        B2: { type: 'list', formulae: [] },
      };
    }).toThrow();
    expect(ws.dataValidations.find('A1')).toEqual(LIST);
  });
});

describe('a rule the sheet holds in pieces', () => {
  it('is read as one rule, not one range at a time', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:C3', WHOLE);
    // Taking a cell out leaves the core holding the rest in two pieces.
    ws.dataValidations.remove('C3');
    expect(ws.core.dataValidations[0]?.ranges).toEqual(['B2:C2', 'B3']);
    // B2 and B3 both hold the rule, and neither piece holds both.
    expect(ws.dataValidations.find('B2:B3')).toEqual(WHOLE);
    expect(ws.dataValidations.find('B2:C3')).toBeUndefined();
    // So putting the rule back on those cells is no change at all.
    const edits = ws.core.edits;
    ws.dataValidations.add('B2:B3', WHOLE);
    expect(ws.core.edits).toBe(edits);
  });

  it('is left as it was when a model asks for just those cells', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:C3', WHOLE);
    ws.dataValidations.remove('C3');
    const held = ws.core.dataValidations[0]?.ranges;
    ws.dataValidations.model = { ...ws.dataValidations.model, G1: LIST };
    // The rule that was there keeps its own ranges: rewriting it would
    // move what a relative reference counts from.
    expect(ws.core.dataValidations[0]?.ranges).toEqual(held);
  });
});

describe('a model the sheet cannot take', () => {
  it('leaves the rules it had', () => {
    const ws = sheet();
    ws.dataValidations.add('B2', WHOLE);
    // The rule already there is kept by this model, and counts too.
    const model: Record<string, typeof LIST | typeof WHOLE> = { B2: WHOLE };
    for (let row = 1; row <= MAX_VALIDATIONS; row++)
      model[`A${row}`] = { ...LIST, formulae: [`"a${row}"`] };
    expect(() => {
      ws.dataValidations.model = model;
    }).toThrow(/data validations/);
    // Nothing was taken away before the count was known.
    expect(ws.dataValidations.find('B2')).toEqual(WHOLE);
    expect(ws.dataValidations.find('A1')).toBeUndefined();
  });
});

describe('a model with a rule over more than one cell', () => {
  it('writes the cells one by one', () => {
    const ws = sheet();
    const rule = { type: 'custom' as const, formulae: ['ISNUMBER(A7)'] };
    ws.dataValidations.model = { A7: rule, A8: rule };
    // ExcelJS writes `sqref="A7:A8"` here, and A8 then checks itself
    // (4.4.0 measured, 2026-12-07). Two entries say what was asked.
    expect(ws.core.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['A7'],
      ['A8'],
    ]);
  });
});

describe('a model that drops a rule holding more than one range', () => {
  it('takes the ranges away in an order that leaves its corner alone', () => {
    const ws = sheet();
    // A relative formula counts from the smallest row and column of all
    // the ranges together (A1 here), so C5:C6 has to go first: dropping
    // A1:A2 first would move that corner and the core would refuse.
    ws.core.addDataValidation(['A1:A2', 'C5:C6'], {
      type: 'custom',
      formula1: 'ISNUMBER(A1)',
    });
    ws.dataValidations.model = {};
    expect(ws.core.dataValidations).toEqual([]);
  });

  it('takes them away as they come when no order leaves it alone', () => {
    const ws = sheet();
    // The corner is A1 — the row from C1:C2, the column from A5:A6 — so
    // either range moves it. The core takes it because the rule counts
    // from nowhere: its formulas mean the same from any cell.
    ws.core.addDataValidation(['A5:A6', 'C1:C2'], {
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
    });
    ws.dataValidations.model = {};
    expect(ws.core.dataValidations).toEqual([]);
  });
});

describe('a model that keeps part of a rule', () => {
  it('shrinks it, as taking those cells away would', () => {
    const ws = sheet();
    ws.core.addDataValidation(['A1:A3'], {
      type: 'custom',
      formula1: 'ISNUMBER(A1)',
    });
    const model = ws.dataValidations.model;
    delete model.A3;
    ws.dataValidations.model = model;
    // Writing A1 and A2 again would make two rules, and A2's would
    // start counting from A2 — so A2 would check A1, not itself
    // (Excel 16.115.2 measured, 2026-12-07). The rule is shrunk
    // instead, which is what `remove('A3')` does to it.
    expect(ws.core.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['A1:A2'],
    ]);
  });

  it('leaves every rule alone when one of them cannot be taken apart', () => {
    const ws = sheet();
    ws.core.addDataValidation(['A5:A6', 'C1:C2'], {
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
    });
    // The corner of this one is E1 — the row from G1:G2, the column
    // from E5:E6 — so no order of its ranges leaves it where it is, and
    // its formula counts from it.
    ws.core.addDataValidation(['E5:E6', 'G1:G2'], {
      type: 'custom',
      formula1: 'ISNUMBER(E5)',
    });
    expect(() => {
      ws.dataValidations.model = {};
    }).toThrow(/relative to its top-left cell/);
    // The first rule was taken away before the second was refused: the
    // core puts it back.
    expect(ws.core.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['A5:A6', 'C1:C2'],
      ['E5:E6', 'G1:G2'],
    ]);
  });
});

describe('a model or a question over a great many cells', () => {
  it('is refused before a cell of it is laid out', () => {
    const ws = sheet();
    const at = performance.now();
    expect(() => {
      ws.dataValidations.model = { 'A1:B1048576': WHOLE };
    }).toThrow(/more than 250000 cells/);
    // Laying those two million cells out takes 740 ms on its own and
    // longer under coverage (measured 2026-12-21), while refusing by the
    // area takes well under a millisecond. The budget sits between the
    // two with room on both sides: 50 ms left no room for the machine
    // having something else to do for a moment.
    expect(performance.now() - at).toBeLessThan(250);
  });

  it('is answered by the corners of the rule, not its cells', () => {
    const ws = sheet();
    ws.core.addDataValidation(['A1:CV1000000'], {
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
    });
    const at = performance.now();
    expect(ws.dataValidations.find('A1:CV1000000')?.type).toBe('whole');
    expect(ws.dataValidations.find('CW1')).toBeUndefined();
    // As above: far below what walking the rule's cells would cost, and
    // far above what the machine's own hiccups cost.
    expect(performance.now() - at).toBeLessThan(250);
  });
});

describe('a model that keeps one cell out of the middle of a rule', () => {
  it('cuts the rule down to it on every side', () => {
    const ws = sheet();
    ws.dataValidations.add('B2:D4', WHOLE);
    ws.dataValidations.model = { C3: WHOLE };
    // The rule is cut above, below, to the left and to the right.
    expect(ws.core.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['C3'],
    ]);
    expect(ws.dataValidations.find('B2')).toBeUndefined();
    expect(ws.dataValidations.find('C3')).toEqual(WHOLE);
  });
});

describe('a rule for every row', () => {
  const ROWS = 10_000;

  // CPU milliseconds (`cpuMillis`). Going over the rules there are for
  // each new one is 10,000 × 10,000 of them, which takes tens of seconds.
  it('is put on, changed and copied in the time its cells take', () => {
    const ws = sheet();
    const start = cpuMillis();
    for (let row = 1; row <= ROWS; row++) {
      ws.getCell(row, 1).dataValidation = { ...LIST };
      ws.dataValidations.add(`B${row}`, { ...WHOLE });
      ws.dataValidations.add(`C${row}:D${row}`, { ...WHOLE });
    }
    for (let row = 1; row <= ROWS; row++)
      ws.getCell(row, 1).dataValidation = { ...(row % 2 ? WHOLE : LIST) };
    const { model } = ws.dataValidations;
    ws.dataValidations.model = model;
    expect(cpuMillis() - start).toBeLessThan(6000);
    expect(ws.dataValidations.find('A9')).toEqual(WHOLE);
    expect(ws.dataValidations.find('A10')).toEqual(LIST);
    expect(ws.core.dataValidations).toHaveLength(3 * ROWS);
  });

  it('is written as one, as ExcelJS writes it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let row = 2; row <= 100; row++) {
      ws.getCell(row, 2).dataValidation = { ...LIST };
      ws.getCell(row, 3).dataValidation = { ...WHOLE };
      // This one counts from its own cell. ExcelJS joins these too, and
      // every cell but the first then checks another (4.4.0 measured,
      // 2026-12-07).
      ws.getCell(row, 4).dataValidation = {
        type: 'custom',
        formulae: ['ISNUMBER(D2)'],
      };
    }
    const bytes = await wb.xlsx.writeBuffer();
    expect(partOf(bytes, 'xl/worksheets/sheet1.xml')).toContain(
      '<dataValidations count="101">',
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const read = back.getWorksheet('S')!;
    expect(
      read.core.dataValidations.slice(0, 4).map((entry) => entry.ranges),
    ).toEqual([['B2:B100'], ['C2:C100'], ['D2'], ['D3']]);
    for (const address of ['B2', 'B100', 'B101', 'C50', 'D50'])
      expect(read.getCell(address).dataValidation, address).toEqual(
        ws.getCell(address).dataValidation,
      );
  });
});
