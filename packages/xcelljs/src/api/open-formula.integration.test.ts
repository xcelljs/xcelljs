import { describe, expect, it } from 'vitest';

import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

/** Excel drops a formula like this without a word (see `checkClosed`). */
const OPEN = 'SUM(B1:B9';
const SAID = `formula has an unclosed parenthesis: ${OPEN}`;

describe('a formula left open is refused wherever one is given', () => {
  function sheet() {
    const workbook = new Workbook();
    return { workbook, ws: workbook.addSheet('S') };
  }

  it('in a cell, which keeps what it had', () => {
    const { ws } = sheet();
    const cell = ws.cell('A1');
    cell.formula = 'B1';
    expect(() => (cell.formula = OPEN)).toThrow(SAID);
    expect(() => (cell.value = { kind: 'formula', formula: OPEN })).toThrow(
      SAID,
    );
    expect(cell.formula).toBe('B1');
  });

  it('in a rule, a validation, a name and a table total', () => {
    const { workbook, ws } = sheet();
    expect(() =>
      ws.addConditionalFormat('A1', { type: 'expression', formula: OPEN }),
    ).toThrow(SAID);
    expect(() =>
      ws.addDataValidation('A1', { type: 'custom', formula1: OPEN }),
    ).toThrow(SAID);
    expect(() => workbook.setName('Total', OPEN)).toThrow(SAID);
    expect(() =>
      ws.addTable({
        name: 'T',
        ref: 'D1:D3',
        totalsRow: true,
        columns: [{ name: 'Qty', totalsFormula: OPEN }],
      }),
    ).toThrow(SAID);
    expect(ws.tables).toEqual([]);
  });

  it('in a streamed row', async () => {
    const writer = new WorkbookWriter();
    const bytes = new Response(writer.readable).arrayBuffer();
    const ws = writer.addSheet('S');
    await expect(async () => {
      await ws.addRow([{ kind: 'formula', formula: OPEN }]);
    }).rejects.toThrow(SAID);
    await ws.addRow([1]);
    await writer.close();
    const back = await Workbook.read(await bytes);
    expect(back.sheets[0]!.cell('A1').value).toEqual({
      kind: 'number',
      value: 1,
    });
  });
});
