/**
 * Data validation through the compat surface, against what ExcelJS 4.4.0
 * gave for the same code (measured 2026-11-26).
 */
import { MAX_VALIDATIONS } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

/**
 * Every rule the ExcelJS README shows (MIT, see NOTICE), with what ExcelJS
 * reads back for it.
 */
const README = [
  [
    { type: 'list', allowBlank: true, formulae: ['"One,Two,Three,Four"'] },
    { type: 'list', allowBlank: true, formulae: ['"One,Two,Three,Four"'] },
  ],
  [
    { type: 'list', allowBlank: true, formulae: ['$D$5:$F$5'] },
    { type: 'list', allowBlank: true, formulae: ['$D$5:$F$5'] },
  ],
  [
    {
      type: 'whole',
      operator: 'notEqual',
      showErrorMessage: true,
      formulae: [5],
      errorTitle: 'Five',
      error: 'The value must not be Five',
    },
    {
      type: 'whole',
      operator: 'notEqual',
      showErrorMessage: true,
      formulae: [5],
      errorTitle: 'Five',
      error: 'The value must not be Five',
    },
  ],
  [
    {
      type: 'decimal',
      operator: 'between',
      allowBlank: true,
      showInputMessage: true,
      formulae: [1.5, 7],
      promptTitle: 'Decimal',
      prompt: 'The value must between 1.5 and 7',
    },
    {
      type: 'decimal',
      operator: 'between',
      allowBlank: true,
      showInputMessage: true,
      formulae: [1.5, 7],
      promptTitle: 'Decimal',
      prompt: 'The value must between 1.5 and 7',
    },
  ],
  [
    {
      type: 'textLength',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [15],
    },
    {
      type: 'textLength',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [15],
    },
  ],
  [
    { type: 'custom', formulae: ['ISNUMBER(A7)'] },
    { type: 'custom', formulae: ['ISNUMBER(A7)'] },
  ],
] as const;

describe('a rule on a cell', () => {
  it('reads back as ExcelJS reads one', () => {
    const ws = new Workbook().addWorksheet('S');
    README.forEach(([given, read], index) => {
      const cell = ws.getCell(index + 1, 1);
      cell.dataValidation = { ...given };
      expect(cell.dataValidation, JSON.stringify(given)).toEqual(read);
    });
  });

  it('can be handed straight to another cell', async () => {
    // What a rule reads back as must be a rule that can be written, or
    // copying one between cells quietly changes it.
    const more = [
      { type: 'whole', operator: 'greaterThan', formulae: ['1+A1'] },
      { type: 'whole', operator: 'greaterThan', formulae: ['$B$1'] },
      {
        type: 'date',
        operator: 'lessThan',
        formulae: [new Date(Date.UTC(2016, 0, 1))],
      },
      { showInputMessage: true, prompt: 'hi' },
    ] as const;
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    [...README.map(([given]) => given), ...more].forEach((given, index) => {
      const a = ws.getCell(index + 1, 1);
      const b = ws.getCell(index + 1, 2);
      a.dataValidation = { ...given };
      b.dataValidation = a.dataValidation;
      expect(b.dataValidation, JSON.stringify(given)).toEqual(a.dataValidation);
    });
    // And again for the rules as a file gives them back.
    const back = (await reread(wb)).getWorksheet('S')!;
    [...README.map(([given]) => given), ...more].forEach((given, index) => {
      const a = back.getCell(index + 1, 1);
      const b = back.getCell(index + 1, 3);
      b.dataValidation = a.dataValidation;
      expect(b.dataValidation, JSON.stringify(given)).toEqual(a.dataValidation);
    });
  });

  it('carries the rules through the file', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    README.forEach(([given], index) => {
      ws.getCell(index + 1, 1).dataValidation = { ...given };
    });
    const back = (await reread(wb)).getWorksheet('S')!;
    README.forEach(([, read], index) => {
      expect(back.getCell(index + 1, 1).dataValidation).toEqual(read);
    });
  });

  it('reads nothing where there is no rule', () => {
    expect(
      new Workbook().addWorksheet('S').getCell('A1').dataValidation,
    ).toBeUndefined();
  });

  it('takes a rule off again', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getCell('A1').dataValidation = null;
    // ExcelJS reads back the `null` it was handed; compat has nothing to
    // read (apps/docs/migration.md).
    expect(ws.getCell('A1').dataValidation).toBeUndefined();
    expect((await reread(wb)).getWorksheet('S')!.core.dataValidations).toEqual(
      [],
    );
  });

  it('replaces a rule with another', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getCell('A1').dataValidation = { type: 'custom', formulae: ['TRUE()'] };
    expect(ws.getCell('A1').dataValidation).toEqual({
      type: 'custom',
      formulae: ['TRUE()'],
    });
    expect(ws.core.dataValidations).toHaveLength(1);
  });

  it('leaves the old rule in place when the new one is refused', () => {
    const ws = new Workbook().addWorksheet('S');
    const first = { type: 'list', formulae: ['"a,b"'] } as const;
    ws.getCell('A1').dataValidation = { ...first };
    for (const bad of [
      { type: 'nope' },
      { type: 'list', operator: 'equal', formulae: ['"a,b"'] },
      { type: 'whole', operator: 'between', formulae: [1] },
      { type: 'whole', formulae: [true] },
      { type: 'list', formulae: ['"a,b"'], errorTitle: 'x'.repeat(33) },
      null,
    ] as never[])
      if (bad !== null)
        expect(() => {
          ws.getCell('A1').dataValidation = bad;
        }).toThrow();
    expect(ws.getCell('A1').dataValidation).toEqual(first);
    expect(ws.core.dataValidations).toHaveLength(1);
  });

  it('leaves a rule over a range alone when it is put straight back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // A rule over two cells, with a reference that counts from its
    // top-left cell: splitting it would move what A8 checks.
    ws.core.addDataValidation('A7:A8', {
      type: 'custom',
      formula1: 'ISNUMBER(A7)',
    });
    const read = ws.getCell('A8').dataValidation;
    ws.getCell('A8').dataValidation = read;
    expect(ws.core.dataValidations).toEqual([
      expect.objectContaining({ ranges: ['A7:A8'] }),
    ]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.dataValidations).toEqual([
      expect.objectContaining({ ranges: ['A7:A8'], formula1: 'ISNUMBER(A7)' }),
    ]);
    // A rule that really is different still replaces it.
    ws.getCell('A8').dataValidation = { type: 'custom', formulae: ['TRUE()'] };
    expect(ws.core.dataValidations).toHaveLength(2);
  });

  it('keeps a rule on the cell it was given, merge or no merge', () => {
    // ExcelJS puts the rule on the covered cell's own address and leaves
    // the top-left cell without one.
    const ws = new Workbook().addWorksheet('S');
    ws.mergeCells('C1:D1');
    ws.getCell('D1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    expect(ws.getCell('D1').dataValidation).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
    });
    expect(ws.getCell('C1').dataValidation).toBeUndefined();
  });
});

describe('what the two spell differently', () => {
  it('counts a rule with no type as validating nothing', async () => {
    // ExcelJS writes no `type` and reads the file's `none` back as `any`:
    // a prompt with no rule behind it.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      showInputMessage: true,
      promptTitle: 'Note',
      prompt: 'hi',
    };
    const expected = {
      type: 'any',
      showInputMessage: true,
      promptTitle: 'Note',
      prompt: 'hi',
    };
    expect(ws.getCell('A1').dataValidation).toEqual(expected);
    expect(
      (await reread(wb)).getWorksheet('S')!.getCell('A1').dataValidation,
    ).toEqual(expected);
  });

  it('refuses a bound on a rule that compares nothing', () => {
    // ExcelJS writes `<formula1>1</formula1>` under no type, where it can
    // never be read; the core says so instead of writing it.
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.getCell('A1').dataValidation = { formulae: [1] };
    }).toThrow(/any rule takes no formulas/);
    expect(ws.core.dataValidations).toEqual([]);
  });

  it('writes ExcelJS’s `error` as the `stop` it means', async () => {
    // `errorStyle` may only be stop, warning or information
    // (ST_DataValidationErrorStyle); ExcelJS writes `error`, which no
    // reader understands, so compat writes `stop` and reads it back.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'whole',
      operator: 'notEqual',
      formulae: [5],
      errorStyle: 'error',
    };
    expect(ws.getCell('A1').dataValidation?.errorStyle).toBeUndefined();
    ws.getCell('A2').dataValidation = {
      type: 'whole',
      operator: 'greaterThan',
      formulae: [0],
      errorStyle: 'warning',
    };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').dataValidation?.errorStyle).toBeUndefined();
    expect(back.getCell('A2').dataValidation?.errorStyle).toBe('warning');
  });

  it('turns a date into the serial the file holds', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const when = new Date(Date.UTC(2016, 0, 1));
    ws.getCell('A1').dataValidation = {
      type: 'date',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [when],
    };
    expect(ws.core.dataValidations[0]?.formula1).toBe('42370');
    const read = (await reread(wb))
      .getWorksheet('S')!
      .getCell('A1').dataValidation;
    expect(read?.formulae?.[0]).toEqual(when);
  });

  it('keeps a time as the time of day, where ExcelJS writes a date’s text', async () => {
    // ExcelJS turns a `Date` into a serial only for a date rule; for a
    // time rule it writes `Date.toString()`, which no reader can use.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'time',
      operator: 'greaterThan',
      formulae: [new Date(Date.UTC(2016, 0, 1, 6, 0, 0))],
    };
    expect(ws.core.dataValidations[0]?.formula1).toBe('0.25');
    const back = (await reread(wb)).getWorksheet('S')!;
    // A time rule reads back as the text the file holds, as in ExcelJS.
    expect(back.getCell('A1').dataValidation?.formulae).toEqual(['0.25']);
  });

  it('carries a number through a copy, where ExcelJS rounds it off', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (const [index, formula] of ['1E2', '1.5', '.5'].entries()) {
      ws.core.addDataValidation(`A${index + 1}`, {
        type: 'whole',
        operator: 'greaterThan',
        formula1: formula,
      });
      const read = ws.getCell(index + 1, 1).dataValidation;
      ws.getCell(index + 1, 2).dataValidation = read;
    }
    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS gives 1, 1 and NaN here, so the copy loses the rule.
    expect(back.getCell('B1').dataValidation?.formulae).toEqual([100]);
    expect(back.getCell('B2').dataValidation?.formulae).toEqual([1.5]);
    expect(back.getCell('B3').dataValidation?.formulae).toEqual([0.5]);
  });

  it('carries a date Excel has and JS has not', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // Serial 60 is Excel's 1900-02-29, a day JS turns into 1 March.
    for (const [index, formula] of ['60', '60.5'].entries()) {
      ws.core.addDataValidation(`A${index + 1}`, {
        type: 'date',
        operator: 'greaterThan',
        formula1: formula,
      });
      ws.getCell(index + 1, 2).dataValidation = ws.getCell(
        index + 1,
        1,
      ).dataValidation;
    }
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.cell('B1').dataValidation?.formula1).toBe('60');
    expect(back.core.cell('B2').dataValidation?.formula1).toBe('60.5');
  });

  it('gives the text back when a bound is no number', () => {
    // ExcelJS runs every whole and textLength bound through `parseInt`,
    // so a rule comparing against a cell reads back as `NaN`; compat
    // gives the formula it holds.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'whole',
      operator: 'greaterThan',
      formulae: ['$B$1'],
    };
    expect(ws.getCell('A1').dataValidation?.formulae).toEqual(['$B$1']);
    ws.getCell('A2').dataValidation = {
      type: 'date',
      operator: 'greaterThan',
      formulae: ['TODAY()'],
    };
    expect(ws.getCell('A2').dataValidation?.formulae).toEqual(['TODAY()']);
  });

  it('keeps a dropdown switched off, which ExcelJS loses', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'list',
      formulae: ['"a,b"'],
      showDropDown: false,
    };
    // ExcelJS keeps this in memory and writes nothing, so the reloaded
    // rule shows the dropdown again (4.4.0 measured, 2026-11-26).
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').dataValidation).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
      showDropDown: false,
    });
  });

  it('writes a formula the way Excel needs it', async () => {
    // ExcelJS writes the text as typed, which Excel reads as `#NAME?` for
    // a function newer than 2007; the core adds the prefix the file needs
    // and takes it off again on the way out, so what comes back is the
    // text ExcelJS gives.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'custom',
      formulae: ['CONCAT(A1)="x"'],
    };
    expect(ws.getCell('A1').dataValidation?.formulae).toEqual([
      'CONCAT(A1)="x"',
    ]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').dataValidation?.formulae).toEqual([
      'CONCAT(A1)="x"',
    ]);
    // The core shows the same display form; that the file holds
    // `_xlfn.CONCAT` is the core's own rule, tested there.
  });

  it('refuses more bounds than a rule compares', () => {
    // ExcelJS writes the first two and drops the rest without a word.
    const ws = new Workbook().addWorksheet('S');
    const first = {
      type: 'whole',
      operator: 'between',
      formulae: [1, 5],
    } as const;
    ws.getCell('A1').dataValidation = { ...first };
    expect(() => {
      ws.getCell('A1').dataValidation = {
        type: 'whole',
        operator: 'between',
        formulae: [1, 5, 9],
      };
    }).toThrow(/one bound, or two for between/);
    expect(ws.getCell('A1').dataValidation).toEqual(first);
  });

  it('puts a range rule back when the sheet has no room for the split', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const rule = { type: 'list', values: ['a', 'b'] } as const;
    ws.core.addDataValidation('A1:A2', rule);
    // Fill the sheet to the number Excel reads, so splitting A1:A2 into
    // two has nowhere to go.
    for (let row = 3; row <= MAX_VALIDATIONS + 1; row++)
      // Each says something else, or the file would hold them as one.
      ws.core.addDataValidation(`A${row}`, { ...rule, prompt: `${row}` });
    expect(ws.core.dataValidations).toHaveLength(MAX_VALIDATIONS);
    expect(() => {
      ws.getCell('A2').dataValidation = {
        type: 'custom',
        formulae: ['TRUE()'],
      };
    }).toThrow(/data validation rules/);
    // A1:A2 is one rule again, not A1 alone. Putting it back moves it to
    // the end of the sheet's list, which changes nothing: rules may not
    // overlap, so their order says nothing.
    expect(
      ws.core.dataValidations.filter(({ ranges }) => ranges.includes('A1:A2')),
    ).toHaveLength(1);
    expect(ws.getCell('A2').dataValidation).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
      allowBlank: true,
      showInputMessage: true,
      showErrorMessage: true,
    });
    // A cell with no rule of its own has nothing to put back, and the
    // sheet is left as full as it was.
    expect(() => {
      ws.getCell('B1').dataValidation = {
        type: 'custom',
        formulae: ['TRUE()'],
      };
    }).toThrow(/data validation rules/);
    expect(ws.getCell('B1').dataValidation).toBeUndefined();
    expect(ws.core.dataValidations).toHaveLength(MAX_VALIDATIONS);

    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.dataValidations).toHaveLength(MAX_VALIDATIONS);
    expect(back.core.cell('A2').dataValidation).toBeDefined();
    // 65,534 rules written and read again: the one test here that is
    // slow by what it is about, which the default five seconds does not
    // always cover while the whole suite runs under coverage.
  }, 30_000);

  it('refuses a bound it cannot write', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.getCell('A1').dataValidation = {
        type: 'whole',
        operator: 'equal',
        formulae: [{} as never],
      };
    }).toThrow(/must be a number, a formula or a date/);
    expect(() => {
      ws.getCell('A1').dataValidation = 'list' as never;
    }).toThrow(/must be an object/);
  });

  it('reads a list the file holds as items back as one quoted string', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.core.addDataValidation('A1', {
      type: 'list',
      values: ['a "b"', 'c'],
    });
    expect(ws.getCell('A1').dataValidation?.formulae).toEqual(['"a ""b"",c"']);
    // And back again, unchanged.
    ws.getCell('B1').dataValidation = ws.getCell('A1').dataValidation;
    expect(ws.core.dataValidations[1]?.values).toEqual(['a "b"', 'c']);
  });

  it('takes a quoted string apart only when it is the whole formula', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').dataValidation = {
      type: 'list',
      formulae: ['"a,b"&"c"'],
    };
    expect(ws.core.dataValidations[0]?.values).toBeUndefined();
    expect(ws.getCell('A1').dataValidation?.formulae).toEqual(['"a,b"&"c"']);
  });
});

describe('a sheet’s own list of validations', () => {
  it('writes what it was given and reads it back the same', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.dataValidations.add('B2:C3', {
      type: 'whole',
      operator: 'between',
      formulae: [1, 10],
    });
    // One cell out of a block leaves the rest of it, as the cell path
    // does, and the blocks are written the way Excel writes them.
    ws.dataValidations.remove('C3');
    ws.dataValidations.add('E1:E4', { type: 'list', formulae: ['"a,b"'] });
    ws.dataValidations.model = {
      ...ws.dataValidations.model,
      G1: { type: 'textLength', operator: 'lessThan', formulae: [5] },
    };
    const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
    expect(
      /<dataValidations[\s\S]*?<\/dataValidations>/.exec(
        partOf(bytes, 'xl/worksheets/sheet1.xml')!,
      )?.[0],
    ).toBe(
      '<dataValidations count="3">' +
        '<dataValidation type="whole" sqref="B2:C2 B3"><formula1>1</formula1><formula2>10</formula2></dataValidation>' +
        '<dataValidation type="list" sqref="E1:E4"><formula1>"a,b"</formula1></dataValidation>' +
        '<dataValidation type="textLength" operator="lessThan" sqref="G1"><formula1>5</formula1></dataValidation>' +
        '</dataValidations>',
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const sheet = back.getWorksheet('S')!;
    expect(Object.keys(sheet.dataValidations.model)).toEqual([
      'B2',
      'C2',
      'B3',
      'E1',
      'E2',
      'E3',
      'E4',
      'G1',
    ]);
    expect(sheet.dataValidations.find('C3')).toBeUndefined();
    // Read and put straight back, it leaves the sheet as the file had it.
    const held = JSON.stringify(sheet.core.dataValidations);
    const gave = sheet.dataValidations.model;
    sheet.dataValidations.model = gave;
    expect(JSON.stringify(sheet.core.dataValidations)).toBe(held);
  });
});

describe('a model over rules the file wrote', () => {
  it('leaves the ones it keeps spelled as the file spelled them', async () => {
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.dataValidations.add('B2:B4', {
      type: 'whole',
      operator: 'between',
      formulae: [1, 10],
    });
    // A file may say more about a rule than xcelljs's model holds.
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace(
              '<dataValidation type="whole"',
              '<dataValidation imeMode="off" type="whole"',
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.getWorksheet('S')!;
    ws.dataValidations.model = {
      ...ws.dataValidations.model,
      G1: { type: 'textLength', operator: 'lessThan', formulae: [5] },
    };
    const out = partOf(
      new Uint8Array(await wb.xlsx.writeBuffer()),
      'xl/worksheets/sheet1.xml',
    )!;
    // The rule the model keeps comes back as the file wrote it, down to
    // what xcelljs only passes through.
    expect(out).toContain(
      '<dataValidation imeMode="off" type="whole" sqref="B2:B4">',
    );
    expect(out).toContain(
      '<dataValidation type="textLength" operator="lessThan" sqref="G1">',
    );
  });

  it('keeps what the file said about one it only shrinks', async () => {
    const first = new Workbook();
    const sheet = first.addWorksheet('S');
    sheet.core.addDataValidation(['B2:B4'], {
      type: 'custom',
      formula1: 'ISNUMBER(B2)',
    });
    const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace(
              '<dataValidation type="custom"',
              '<dataValidation imeMode="off" type="custom"',
            ),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.getWorksheet('S')!;
    const model = ws.dataValidations.model;
    delete model.B4;
    ws.dataValidations.model = model;
    const out = partOf(
      new Uint8Array(await wb.xlsx.writeBuffer()),
      'xl/worksheets/sheet1.xml',
    )!;
    // The rule shrank, as `remove('B4')` shrinks it: one rule still,
    // counting from B2, with what the file said about it.
    expect(out).toContain(
      '<dataValidation imeMode="off" type="custom" allowBlank="1" ' +
        'showInputMessage="1" showErrorMessage="1" sqref="B2:B3">',
    );
    expect(out).toContain('<dataValidations count="1">');
  });
});
