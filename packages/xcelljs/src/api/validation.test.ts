import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { collectStream } from '../util/bytes';
import { XcellError, XmlError } from '../util/errors';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

const day = (year: number, month: number, date: number, hour = 0) => ({
  year,
  month,
  day: date,
  hour,
  minute: 0,
  second: 0,
  millisecond: 0,
});

describe('data validation API', () => {
  it('stores formulas as Excel does and shows them as Excel shows them', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addDataValidation('A1', {
      type: 'custom',
      formula1: '=XLOOKUP(A1,$C:$C,$D:$D)>0',
    });
    expect(ws.dataValidations[0]!.formula1).toBe('XLOOKUP(A1,$C:$C,$D:$D)>0');
    const back = await Workbook.read(await wb.write());
    expect(
      back.document.sheets[0]!.worksheet!.validations.list()[0]!.rule.formula1,
    ).toBe('_xlfn.XLOOKUP(A1,$C:$C,$D:$D)>0');
  });

  it('takes a list as long as Excel does, however its quotes are written', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const values = [`"${'x'.repeat(250)}"`, 'yz'];
    expect(values.join(',')).toHaveLength(255);
    ws.addDataValidation('A1', { type: 'list', values });
    const back = await Workbook.read(await wb.write());
    expect(back.sheets[0]!.dataValidations[0]!.values).toEqual(values);
  });

  it('adds, reads back and removes rules', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addDataValidation('B2:B100', {
      type: 'list',
      values: ['Yes', 'No', 'Say "maybe"'],
      promptTitle: 'Answer',
      prompt: 'Pick one',
    });
    ws.addDataValidation(['C2:C100', 'E2'], {
      type: 'whole',
      operator: 'greaterThanOrEqual',
      formula1: '=0',
      errorStyle: 'warning',
      error: 'Must be positive',
    });
    ws.addDataValidation('D2', {
      type: 'list',
      formula1: '$H$1:$H$9',
      dropdown: false,
      allowBlank: false,
    });
    ws.addDataValidation('F2 G2', { type: 'custom', formula1: 'ISNUMBER(F2)' });
    ws.addDataValidation('H2', {
      type: 'any',
      prompt: 'Free text',
      showErrorMessage: false,
    });
    const list = {
      type: 'list',
      values: ['Yes', 'No', 'Say "maybe"'],
      allowBlank: true,
      dropdown: true,
      showInputMessage: true,
      showErrorMessage: true,
      errorStyle: 'stop',
      promptTitle: 'Answer',
      prompt: 'Pick one',
    };
    expect(ws.cell('B50').dataValidation).toEqual(list);
    expect(ws.cell('A1').dataValidation).toBeUndefined();
    const reopened = await Workbook.read(await wb.write());
    const back = reopened.sheet('S')!;
    expect(back.dataValidations).toEqual([
      { ranges: ['B2:B100'], ...list },
      {
        ranges: ['C2:C100', 'E2'],
        type: 'whole',
        operator: 'greaterThanOrEqual',
        formula1: '0',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        errorStyle: 'warning',
        error: 'Must be positive',
      },
      {
        ranges: ['D2'],
        type: 'list',
        formula1: '$H$1:$H$9',
        allowBlank: false,
        dropdown: false,
        showInputMessage: true,
        showErrorMessage: true,
        errorStyle: 'stop',
      },
      {
        ranges: ['F2', 'G2'],
        type: 'custom',
        formula1: 'ISNUMBER(F2)',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        errorStyle: 'stop',
      },
      {
        ranges: ['H2'],
        type: 'any',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: false,
        errorStyle: 'stop',
        prompt: 'Free text',
      },
    ]);
    expect(() => back.addDataValidation('B5', { type: 'any' })).toThrow(
      /overlaps/,
    );
    expect(back.removeDataValidation('B2:B50')).toBe(true);
    expect(back.removeDataValidation('A1')).toBe(false);
    expect(back.dataValidations[0]!.ranges).toEqual(['B51:B100']);
    back.addDataValidation('J1', {
      type: 'decimal',
      operator: 'lessThan',
      formula1: 2.5,
    });
    expect(back.cell('J1').dataValidation!.formula1).toBe('2.5');
    // The rewritten element keeps its start tag and counts its rules.
    const again = await Workbook.read(await reopened.write());
    expect(again.sheet('S')!.dataValidations).toHaveLength(6);
    expect(() => again.sheet('S')!.removeDataValidation('F2')).toThrow(
      /relative to its top-left cell/,
    );
    again.sheet('S')!.removeDataValidation('A1:Z200');
    const empty = await Workbook.read(await again.write());
    expect(empty.sheet('S')!.dataValidations).toEqual([]);
  });

  it('counts dates in the workbook’s date system', async () => {
    const wb1904 = await Workbook.read(
      readFileSync(
        new URL(
          '../../../../fixtures/xlsx/xlsxwriter-date1904.xlsx',
          import.meta.url,
        ),
      ),
    );
    const ws = wb1904.sheets[0]!;
    ws.addDataValidation('K1', {
      type: 'date',
      formula1: day(2026, 1, 1),
      formula2: day(2026, 12, 31),
    });
    ws.addDataValidation('K2', {
      type: 'time',
      operator: 'lessThan',
      formula1: day(2026, 1, 1, 18),
    });
    expect(ws.cell('K1').dataValidation).toMatchObject({
      formula1: '44561', // 46023 in the 1900 system, minus 1462 days
      formula2: '44925',
    });
    expect(ws.cell('K2').dataValidation!.formula1).toBe('0.75');
    const ws1900 = new Workbook().addSheet('S');
    ws1900.addDataValidation('A1', {
      type: 'date',
      operator: 'greaterThan',
      formula1: day(2026, 1, 1),
    });
    expect(ws1900.cell('A1').dataValidation!.formula1).toBe('46023');
  });

  it('refuses invalid rules', () => {
    const ws = new Workbook().addSheet('S');
    const bad: [unknown, RegExp | (new (message: string) => Error)][] = [
      [null, TypeError],
      [{ type: 'number' }, /type must be one of/],
      [{ type: 'whole', operator: 'over', formula1: '1' }, /operator must/],
      [{ type: 'list', operator: 'equal', values: ['a'] }, /takes no operator/],
      [{ type: 'any', errorStyle: 'loud' }, /errorStyle/],
      [{ type: 'any', allowBlank: 1 }, TypeError],
      [{ type: 'any', prompt: 5 }, TypeError],
      [{ type: 'any', promptTitle: 'x'.repeat(33) }, /32 characters/],
      [{ type: 'any', error: 'bad \u0001' }, XmlError],
      [{ type: 'custom', formula1: 'A1="\u0002"' }, XmlError],
      [{ type: 'list', values: ['\uFFFE'] }, XmlError],
      [{ type: 'any', error: 'x'.repeat(256) }, /255 characters/],
      [{ type: 'whole', operator: 'equal', formula1: '' }, /formula1 is empty/],
      [{ type: 'whole', operator: 'equal', formula1: NaN }, /finite/],
      [{ type: 'whole', operator: 'equal', formula1: true }, TypeError],
      [
        { type: 'whole', operator: 'equal', formula1: day(2026, 1, 1) },
        /only date and time/,
      ],
      [{ type: 'whole', values: ['a'] }, /only a list rule takes values/],
      [{ type: 'list', values: ['a'], formula1: 'B1' }, /not both/],
      [{ type: 'list', values: [] }, /at least one value/],
      [{ type: 'list', values: [1] }, TypeError],
      [{ type: 'list', values: ['a,b'] }, /contains a comma/],
      [{ type: 'list', values: ['x'.repeat(256)] }, /Excel allows 255/],
      [{ type: 'any', formula1: '1' }, /takes no formulas/],
      [{ type: 'list' }, /needs formula1 or values/],
      [{ type: 'custom' }, /needs formula1$/],
      [{ type: 'whole', formula1: '1' }, /between rule needs formula2/],
      [
        { type: 'whole', operator: 'equal', formula1: '1', formula2: '2' },
        /formula2 is only/,
      ],
      [
        { type: 'whole', operator: 'equal', formula1: '1', dropdown: true },
        /only a list rule has a dropdown/,
      ],
    ];
    for (const [rule, error] of bad)
      expect(() => ws.addDataValidation('A1', rule as never)).toThrow(error);
    expect(() => ws.addDataValidation('', { type: 'any' })).toThrow(
      /at least one range/,
    );
    expect(() => ws.addDataValidation('nope', { type: 'any' })).toThrow(
      XcellError,
    );
    ws.addDataValidation('A1', { type: 'list', values: ['x'.repeat(253)] });
    expect(ws.dataValidations).toHaveLength(1);
  });

  it('streams rules after the rows', async () => {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        await ws.addRow(['a']);
        ws.addDataValidation('A2:A9', { type: 'list', values: ['x', 'y'] });
        await ws.commit();
        expect(() =>
          ws.addDataValidation('B1', { type: 'list', values: ['x'] }),
        ).toThrow(/already committed/);
        await writer.close();
      })(),
    ]);
    const ws = (await Workbook.read(bytes)).sheet('S')!;
    expect(ws.cell('A5').dataValidation).toMatchObject({ values: ['x', 'y'] });
  });
});

describe('removing data validation from several ranges', () => {
  it('takes all of it away, or none of it', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addDataValidation(['A5:A6', 'C1:C2'], {
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '10',
    });
    // The cell this one counts from is E1 — the row from G1:G2, the
    // column from E5:E6 — so losing either range moves it.
    ws.addDataValidation(['E5:E6', 'G1:G2'], {
      type: 'custom',
      formula1: 'ISNUMBER(E5)',
    });
    expect(() =>
      ws.removeDataValidations(['A5:A6', 'C1:C2', 'E5:E6', 'G1:G2']),
    ).toThrow(/relative to its top-left cell/);
    // The first rule had already gone when the second was refused.
    expect(ws.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['A5:A6', 'C1:C2'],
      ['E5:E6', 'G1:G2'],
    ]);
    expect(ws.removeDataValidations(['C1:C2', 'A5:A6'])).toBe(true);
    expect(ws.dataValidations.map((entry) => entry.ranges)).toEqual([
      ['E5:E6', 'G1:G2'],
    ]);
    // Ranges no rule covers change nothing.
    expect(ws.removeDataValidations(['Z1', 'Z2'])).toBe(false);
  });
});
