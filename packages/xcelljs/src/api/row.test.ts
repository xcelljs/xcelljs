import type { WorksheetPart } from '../codec/worksheet';

import { describe, expect, it } from 'vitest';

import { XcellError } from '../util/errors';
import { MAX_ROW_HEIGHT } from './row';
import { Workbook } from './workbook';

function sheet() {
  return new Workbook().addSheet('S');
}

describe('Row', () => {
  it('sets and clears the height with customHeight', async () => {
    const wb = new Workbook();
    const row = wb.addSheet('S').row(3);
    expect(row.index).toBe(3);
    expect(row.height).toBeUndefined();
    row.height = 30.5;
    expect(row.height).toBe(30.5);
    const reread = await Workbook.read(await wb.write());
    expect(reread.sheets[0]!.row(3).height).toBe(30.5);
    row.height = undefined;
    expect(row.height).toBeUndefined();
  });

  it('hides rows and sets outline levels', () => {
    const row = sheet().row(2);
    row.hidden = true;
    row.outlineLevel = 3;
    expect(row.hidden).toBe(true);
    expect(row.outlineLevel).toBe(3);
    row.hidden = false;
    row.outlineLevel = 0;
    expect(row.hidden).toBe(false);
    expect(row.outlineLevel).toBe(0);
  });

  it('validates values', () => {
    const row = sheet().row(1);
    expect(() => (row.height = -1)).toThrow(XcellError);
    expect(() => (row.height = MAX_ROW_HEIGHT + 1)).toThrow(/row height/);
    expect(() => (row.height = Number.NaN)).toThrow(/row height/);
    expect(() => (row.outlineLevel = 8)).toThrow(/outline level/);
    expect(() => (row.outlineLevel = 1.5)).toThrow(/outline level/);
    expect(() => (row.hidden = 'yes' as never)).toThrow(TypeError);
  });

  it('has a default style that empty and new cells take, while styled cells keep theirs', () => {
    const ws = sheet();
    ws.cell('B2').value = 1;
    ws.cell('B2').style = { font: { italic: true } };
    const row = ws.row(2);
    expect(row.style.font.bold).toBeUndefined();
    row.style = { font: { bold: true } };
    expect(row.style.font.bold).toBe(true);
    expect(ws.cell('A2').style.font.bold).toBe(true); // empty cell shows it
    ws.cell('C2').value = 'new';
    expect(ws.cell('C2').style.font.bold).toBe(true); // a new cell starts with it
    expect(ws.cell('B2').style.font).toMatchObject({ italic: true });
    expect(ws.cell('B2').style.font.bold).toBeUndefined();
    expect(row.cell(3).value).toEqual({ kind: 'string', value: 'new' });
  });
});

describe('Row check', () => {
  it('says what a row write would say, changing nothing', () => {
    const row = sheet().row(3);
    row.check({});
    row.check({
      height: 20,
      hidden: true,
      outlineLevel: 2,
      style: { font: { bold: true } },
    });
    // Asking changed nothing.
    expect([row.height, row.hidden, row.outlineLevel]).toEqual([
      undefined,
      false,
      0,
    ]);
    expect(() => row.check({ height: -1 })).toThrow(XcellError);
    expect(() => row.check({ hidden: 'yes' as unknown as boolean })).toThrow(
      TypeError,
    );
    expect(() => row.check({ outlineLevel: 8 })).toThrow(XcellError);
    expect(() =>
      row.check({ style: { numberFormat: 5 as unknown as string } }),
    ).toThrow();
  });
});

describe('Row read from a file', () => {
  it('treats customFormat without s as the default style', () => {
    const ws = new Workbook().addSheet('S');
    const part = (ws as unknown as { part: WorksheetPart }).part;
    part.updateRow(1, () => [{ name: 'customFormat', value: '1' }]);
    expect(ws.row(1).style.numberFormat).toBe('General');
    expect(ws.cell('A1').style.numberFormat).toBe('General');
  });
});

describe('a row’s own style', () => {
  it('says whether the row sets one', () => {
    const ws = new Workbook().addSheet('S');
    expect(ws.row(1).hasOwnStyle).toBe(false);
    ws.row(1).height = 30;
    expect(ws.row(1).hasOwnStyle).toBe(false);
    ws.row(1).style = { font: { bold: true } };
    expect(ws.row(1).hasOwnStyle).toBe(true);
  });

  it('takes it away again, which the default style does not', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.column('B').style = { numberFormat: '0.00%' };
    ws.row(1).style = { font: { bold: true } };
    ws.row(1).height = 30;
    ws.row(1).clearStyle();
    expect(ws.row(1).hasOwnStyle).toBe(false);
    // The row keeps everything else it carries, and its cells see the
    // column's format again.
    expect(ws.row(1).height).toBe(30);
    ws.cell('B1').value = 0.25;
    expect(ws.cell('B1').style.numberFormat).toBe('0.00%');
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.row(1).hasOwnStyle).toBe(false);
    expect(back.row(1).height).toBe(30);
  });
});
