/**
 * Changes made inside what a cell, a sheet or a workbook hands over.
 * ExcelJS 4.4.0 wrote each of these to its file (measured 2027-01-02),
 * unless a test says otherwise. Formats are in `live-style.test.ts`.
 */
import { describe, expect, it } from 'vitest';

import { Workbook, type Worksheet } from './index';

const sheet = () => new Workbook().addWorksheet('S');

/** The sheet as it reads once it has been through a file. */
async function saved(ws: Worksheet): Promise<Worksheet> {
  const wb = new Workbook();
  await wb.xlsx.load(await ws.workbook.xlsx.writeBuffer());
  return wb.getWorksheet('S')!;
}

/** Runs the check on the sheet as it stands, and on the one in the file. */
async function both(ws: Worksheet, check: (ws: Worksheet) => void) {
  check(ws);
  check(await saved(ws));
}

const rule = (formula: string, style = { font: { bold: true } }) => ({
  type: 'expression',
  priority: 1,
  formulae: [formula],
  style,
});

describe('a cell', () => {
  it('keeps a run added to its rich text', async () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = { richText: [{ text: 'a' }] };
    const held = cell.value as { richText: { text: string; font?: object }[] };
    held.richText.push({ text: 'b' });
    held.richText[0]!.text = 'x';
    held.richText[1]!.font = { bold: true };
    await both(ws, (one) => {
      expect(one.getCell('A1').value).toEqual({
        richText: [{ text: 'x' }, { text: 'b', font: { bold: true } }],
      });
    });
    cell.value = 'other';
    held.richText.pop();
    expect(cell.value).toBe('other');
  });

  it('keeps it from any cell of a merged block', () => {
    const ws = sheet();
    ws.mergeCells('A1:B1');
    ws.getCell('B1').value = { richText: [{ text: 'a' }] };
    const held = ws.getCell('B1').value as { richText: { text: string }[] };
    held.richText[0]!.text = 'b';
    expect(ws.getCell('A1').value).toEqual({ richText: [{ text: 'b' }] });
    ws.getCell('A1').value = 1;
    expect(() => (held.richText[0]!.text = 'c')).toThrow(
      'the value of B1 has changed since',
    );
  });

  it('keeps a change to its data validation, and alone has it', async () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    ws.dataValidations.add('A1:A2', { type: 'list', formulae: ['"a,b"'] });
    cell.dataValidation!.allowBlank = true;
    cell.dataValidation!.formulae![0] = '"c"';
    await both(ws, (one) => {
      expect(one.getCell('A1').dataValidation).toEqual({
        type: 'list',
        formulae: ['"c"'],
        allowBlank: true,
      });
      expect(one.getCell('A2').dataValidation!.formulae).toEqual(['"a,b"']);
    });
    const held = cell.dataValidation!;
    cell.dataValidation = { type: 'list', formulae: ['"d"'] };
    held.allowBlank = false;
    expect(cell.dataValidation.formulae).toEqual(['"d"']);
    ws.getCell('A1').dataValidation = undefined;
    const other = ws.getCell('A2');
    const rule2 = other.dataValidation!;
    ws.getCell('A2').dataValidation = undefined;
    expect(() => (rule2.allowBlank = true)).toThrow(
      'the data validation of A2 has changed',
    );
  });

  it('keeps a change to its note', async () => {
    const ws = sheet();
    const cell = ws.getCell('A1');
    cell.value = 1;
    cell.note = { texts: [{ text: 'a', font: { bold: true } }] };
    const note = cell.note as Exclude<typeof cell.note, string | undefined>;
    note.texts!.push({ text: 'b' });
    note.texts![0]!.text = 'z';
    // ExcelJS's README, "Cell Comments Margins".
    note.margins = { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] };
    await both(ws, (one) => {
      expect(one.getCell('A1').note).toMatchObject({
        texts: [{ text: 'z', font: { bold: true } }, { text: 'b' }],
        margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
      });
    });
    ws.getCell('A1').note = 'plain';
    expect(() => note.texts!.pop()).toThrow('the note of A1 has changed');
    cell.note = 'plainer';
    expect(cell.note).toBe('plainer');
  });
});

describe('a sheet', () => {
  it('keeps a change to its views', async () => {
    const ws = sheet();
    ws.views = [{ state: 'frozen', xSplit: 1 }];
    const view = () => ws.views[0] as { ySplit: number; topLeftCell: string };
    view().ySplit = 2;
    ws.views[0]!.showGridLines = false;
    await both(ws, (one) => {
      // The freeze has moved, and the first cell past it with it.
      expect(one.views).toMatchObject([
        { xSplit: 1, ySplit: 2, topLeftCell: 'B3', showGridLines: false },
      ]);
    });
    view().topLeftCell = 'D9';
    view().ySplit = 3;
    expect(ws.views[0]!.topLeftCell).toBe('D9');
    const held = ws.views;
    ws.core.views = [];
    expect(() => held.pop()).toThrow('the views of "S" has changed');
  });

  it('has no view until one is said, and keeps one pushed', async () => {
    const ws = sheet();
    expect(ws.views).toEqual([]);
    ws.views.push({ state: 'frozen', ySplit: 1 } as never);
    await both(ws, (one) => {
      expect(one.views).toMatchObject([{ state: 'frozen', ySplit: 1 }]);
    });
    // One said to be as it was is one that was said.
    const plain = (await saved(sheet())).views;
    const other = sheet();
    other.views = plain;
    expect(other.views).toEqual(plain);
  });

  it('keeps a change to its filter', async () => {
    const ws = sheet();
    ws.autoFilter = { from: 'A1', to: { row: 2, column: 2 } };
    const filter = ws.autoFilter as { from: string; to: { column: number } };
    filter.to.column = 4;
    filter.from = 'B1';
    await both(ws, (one) => {
      const held = one.autoFilter;
      expect(typeof held === 'string' ? held : one.core.autoFilter).toBe(
        'B1:D2',
      );
    });
    expect(ws.autoFilter).toEqual({ from: 'B1', to: { row: 2, column: 4 } });
    ws.core.autoFilter = undefined;
    expect(() => (filter.from = 'A1')).toThrow('the filter of "S" has changed');
  });

  it('keeps a change to its data validations', async () => {
    const ws = sheet();
    ws.getCell('A1').dataValidation = { type: 'list', formulae: ['"a"'] };
    const { model } = ws.dataValidations;
    model['A1']!.allowBlank = true;
    model['B1'] = { type: 'list', formulae: ['"b"'] };
    await both(ws, (one) => {
      expect(one.getCell('A1').dataValidation!.allowBlank).toBe(true);
      expect(one.getCell('B1').dataValidation!.formulae).toEqual(['"b"']);
    });
    delete model['A1'];
    expect(ws.getCell('A1').dataValidation).toBeUndefined();
    ws.dataValidations.remove('B1');
    expect(() => delete model['B1']).toThrow('the data validations of "S"');
    ws.dataValidations.model = {};
    expect(ws.dataValidations.model).toEqual({});
  });
});

describe('the conditional formatting of a sheet', () => {
  const two = () => {
    const ws = sheet();
    ws.addConditionalFormatting({ ref: 'A1:A3', rules: [rule('A1>1')] });
    ws.addConditionalFormatting({ ref: 'B1:B3', rules: [rule('B1>1')] });
    return ws;
  };
  const refs = (ws: Worksheet) => ws.conditionalFormattings.map((c) => c.ref);

  it('takes what is pushed and lets go of what is taken out', async () => {
    const ws = two();
    const all = ws.conditionalFormattings;
    all.push({ ref: 'C1', rules: [rule('C1>1')] });
    all.push({ ref: 'D1', rules: [rule('D1>1')] });
    await both(ws, (one) => {
      expect(refs(one)).toEqual(['A1:A3', 'B1:B3', 'C1', 'D1']);
    });
    all.splice(1, 2);
    await both(ws, (one) => {
      expect(refs(one)).toEqual(['A1:A3', 'D1']);
    });
    all.length = 0;
    expect(ws.core.conditionalFormats).toEqual([]);
  });

  it('can be assigned, as the array with some taken out is', () => {
    const ws = two();
    ws.conditionalFormattings = ws.conditionalFormattings.filter(
      (one) => one.ref !== 'A1:A3',
    );
    expect(refs(ws)).toEqual(['B1:B3']);
    const other = sheet();
    other.conditionalFormattings = ws.conditionalFormattings;
    expect(refs(other)).toEqual(['B1:B3']);
    other.conditionalFormattings = [];
    expect(refs(other)).toEqual([]);
    expect(() => (other.conditionalFormattings = {} as never)).toThrow(
      'conditional formattings must be an array',
    );
  });

  it('takes a change inside an entry that ranks last', async () => {
    const ws = two();
    const last = ws.conditionalFormattings[1]!;
    last.ref = 'B1:B9';
    last.rules[0]!['formulae'] = ['B1>5'];
    await both(ws, (one) => {
      expect(refs(one)).toEqual(['A1:A3', 'B1:B9']);
      expect(one.conditionalFormattings[1]!.rules[0]!['formulae']).toEqual([
        'B1>5',
      ]);
    });
  });

  it('refuses one that would change which rule comes first', () => {
    // ExcelJS writes it with the number the rule has; written again here,
    // a rule is numbered after the ones on the sheet.
    const ws = two();
    const [first] = ws.conditionalFormattings;
    expect(() => (first!.ref = 'A1:A9')).toThrow(
      /cannot change a conditional formatting in place/,
    );
    expect(refs(ws)).toEqual(['A1:A3', 'B1:B3']);
  });

  it('leaves the sheet as it was where a new one is refused', () => {
    const ws = two();
    const all = ws.conditionalFormattings;
    expect(() => all.splice(0, 2, { ref: 'nope', rules: [] })).toThrow();
    expect(all).toHaveLength(2);
    expect(refs(ws)).toEqual(['A1:A3', 'B1:B3']);
  });

  it('has to be read again once something else changed it', () => {
    const ws = two();
    const all = ws.conditionalFormattings;
    ws.removeConditionalFormatting(0);
    expect(() => all.pop()).toThrow(
      'the conditional formatting of "S" has changed since',
    );
    expect(refs(ws)).toEqual(['B1:B3']);
  });
});

describe('a conditional format Excel 2010 brought', () => {
  const stars = {
    type: 'iconSet',
    priority: 9,
    iconSet: '3Stars',
    cfvo: [0, 33, 67].map((value) => ({ type: 'percent', value })),
  };

  it('has the array read again where it joins the rules of its cells', () => {
    const ws = sheet();
    ws.addConditionalFormatting({ ref: 'A1:A3', rules: [rule('A1>1')] });
    const all = ws.conditionalFormattings;
    all.push({ ref: 'A1:A3', rules: [stars] });
    expect(ws.conditionalFormattings).toHaveLength(1);
    expect(ws.conditionalFormattings[0]!.rules).toHaveLength(2);
    expect(() => all.pop()).toThrow(/has changed since/);
  });

  it('is not written again', () => {
    const ws = sheet();
    ws.addConditionalFormatting({ ref: 'A1:A3', rules: [stars] });
    expect(() => (ws.conditionalFormattings[0]!.ref = 'A1:A9')).toThrow(
      /cannot change a conditional formatting in place/,
    );
  });
});

describe('a workbook', () => {
  it('keeps a change to its windows', async () => {
    const ws = sheet();
    const wb = ws.workbook;
    wb.views = [{ x: 0, y: 0, width: 100, height: 100 }];
    wb.views[0]!.width = 200;
    wb.views.push({ x: 1, y: 1, width: 50, height: 50 });
    await both(ws, (one) => {
      expect(one.workbook.views).toMatchObject([{ width: 200 }, { width: 50 }]);
    });
    const held = wb.views;
    wb.xcelljs.views = [];
    expect(() => held.pop()).toThrow('the views of the workbook');
  });
});
