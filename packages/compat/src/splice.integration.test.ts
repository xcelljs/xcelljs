/**
 * Putting rows in and taking them out, against what ExcelJS 4.4.0 gave
 * for the same code (measured 2026-11-26). Where the two differ it is
 * because ExcelJS leaves the sheet broken; each case says how.
 */
import type { Worksheet } from './worksheet';

import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

function sheet(): ReturnType<Workbook['addWorksheet']> {
  const ws = new Workbook().addWorksheet('S');
  for (let r = 1; r <= 8; r++) ws.getCell(r, 1).value = `r${r}`;
  return ws;
}

describe('splicing rows', () => {
  it('replaces rows, as an array splice does', () => {
    const ws = sheet();
    ws.spliceRows(3, 1, ['x1'], ['x2']);
    // ExcelJS gave exactly this.
    expect(
      [1, 2, 3, 4, 5, 6, 7, 8, 9].map((r) => ws.getCell(r, 1).value),
    ).toEqual(['r1', 'r2', 'x1', 'x2', 'r4', 'r5', 'r6', 'r7', 'r8']);
    expect(ws.rowCount).toBe(9);
  });

  it('takes rows out, puts rows in, and does neither', () => {
    const out = sheet();
    out.spliceRows(2, 3);
    expect([1, 2, 3].map((r) => out.getCell(r, 1).value)).toEqual([
      'r1',
      'r5',
      'r6',
    ]);
    expect(out.rowCount).toBe(5);

    const into = sheet();
    into.spliceRows(2, 0, ['a'], ['b']);
    expect([1, 2, 3, 4].map((r) => into.getCell(r, 1).value)).toEqual([
      'r1',
      'a',
      'b',
      'r2',
    ]);
    expect(into.rowCount).toBe(10);

    // As many in as out: nothing moves, the rows are written over.
    const same = sheet();
    same.spliceRows(2, 2, ['a'], ['b']);
    expect([1, 2, 3, 4].map((r) => same.getCell(r, 1).value)).toEqual([
      'r1',
      'a',
      'b',
      'r4',
    ]);
    expect(same.rowCount).toBe(8);
  });

  it('refuses a row it cannot write, before anything moves', () => {
    const was = [1, 2, 3, 4].map((r) => `r${r}`);
    const ws = sheet();
    expect(() => ws.spliceRows(3, 1, ['ok'], ['x'.repeat(32_768)])).toThrow();
    expect([1, 2, 3, 4].map((r) => ws.getCell(r, 1).value)).toEqual(was);
    expect(ws.rowCount).toBe(8);

    // As many rows in as out, so nothing moves and nothing is written.
    const same = sheet();
    expect(() => same.spliceRows(3, 2, ['ok'], ['x'.repeat(32_768)])).toThrow();
    expect([1, 2, 3, 4].map((r) => same.getCell(r, 1).value)).toEqual(was);
  });

  it('refuses a start or a count that is no row', () => {
    const ws = sheet();
    for (const [start, count] of [
      [0, 1],
      [1.5, 1],
      [1, -1],
      [1, 1.5],
    ])
      expect(() => ws.spliceRows(start!, count!)).toThrow(
        /must be a whole number/,
      );
  });
});

describe('what reads the rows that move', () => {
  it('follows them, where ExcelJS leaves it behind', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 8; r++) ws.getCell(r, 1).value = r;
    ws.getCell('B5').value = { formula: 'A5*2', result: 0 };
    ws.getCell('E5').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getCell('G5').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.mergeCells('D6:D7');

    ws.spliceRows(3, 1, ['x1'], ['x2']);

    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS moved the formula's cell but not the formula: it wrote
    // `A5*2` into B6, where it reads the wrong row.
    expect(back.getCell('B6').formula).toBe('A6*2');
    // ExcelJS left the rule on E5 and the merge went to D8:D9 (the one
    // thing it does move).
    expect(back.getCell('E6').dataValidation).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
    });
    expect(back.getCell('E5').dataValidation).toBeUndefined();
    expect(back.getCell('G6').hyperlink).toBe('https://example.com');
    // One row went out and two came in, so the merge below moved down
    // by one. ExcelJS moved it by two — it counts the rows it put in
    // rather than the difference — and wrote `D8:D9`.
    expect(back.core.merges).toEqual(['D7:D8']);
  });

  it('grows a merge the rows go into, where ExcelJS drops it', async () => {
    // ExcelJS wrote no `<mergeCells>` entry at all for a merge spanning
    // the point rows are put into (4.4.0 measured, 2026-11-26); Excel
    // grows it, which is what the core does.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('C2').value = 'm';
    ws.mergeCells('C2:C4');
    ws.spliceRows(3, 0, ['x1']);
    expect((await reread(wb)).getWorksheet('S')!.core.merges).toEqual([
      'C2:C5',
    ]);
  });

  it('asks the rows it is given about each other', async () => {
    // Each of these is a value the sheet would take on its own: an array
    // formula over two rows, and a plain value in the second of them.
    // Together they are not, and nothing may move before that is known.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 6; r++) ws.getCell(r, 1).value = `r${r}`;
    expect(() =>
      ws.spliceRows(
        3,
        1,
        [
          {
            formula: 'ROW(A3:A4)',
            result: 0,
            shareType: 'array',
            ref: 'A3:A4',
          } as never,
        ],
        ['plain'],
      ),
    ).toThrow(/array formula/);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([1, 2, 3, 4, 5, 6, 7].map((r) => back.getCell(r, 1).value)).toEqual([
      'r1',
      'r2',
      'r3',
      'r4',
      'r5',
      'r6',
      null,
    ]);
  });

  it('refuses a value bringing a link into one a row insert grows', async () => {
    // The file holds a link over `F1:F3`; the new row lands inside it
    // once it has grown, and a link on a range is the range's.
    const wb = new Workbook();
    await wb.xlsx.load(
      await (
        await import('node:fs/promises')
      ).readFile(
        new URL(
          '../../../fixtures/xlsx/synthetic-ranges.xlsx',
          import.meta.url,
        ),
      ),
    );
    const ws = wb.getWorksheet(1)!;
    expect(() =>
      ws.insertRow(2, [
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        { text: 'x', hyperlink: 'https://other.example' } as never,
      ]),
    ).toThrow(/can only be changed as a whole/);
    const back = (await reread(wb)).getWorksheet(1)!;
    expect(back.core.hyperlinks).toEqual([
      { ref: 'A1:C1', url: 'https://example.com' },
      { ref: 'F1:F3', url: 'https://example.com' },
    ]);
    expect(back.getCell('A2').value).toBe(1);
  });

  it('says so when the rows cannot move', () => {
    // Excel refuses to change part of an array formula, and so does the
    // core; ExcelJS writes the sheet and leaves the formula behind.
    const ws = sheet();
    ws.core.cell('D2').value = {
      kind: 'formula',
      formula: 'ROW(D2:D4)',
      array: { ref: 'D2:D4' },
    };
    expect(() => ws.spliceRows(3, 1)).toThrow(/array formula/);
    expect(ws.getCell('A3').value).toBe('r3');
    expect(ws.rowCount).toBe(8);

    // Nor can a row be pushed past the last one the sheet has.
    const full = sheet();
    full.getCell(1_048_576, 1).value = 'last';
    expect(() => full.spliceRows(3, 0, ['a'])).toThrow(/last row/);
    expect(full.getCell('A3').value).toBe('r3');
  });
});

describe('when a write is turned down', () => {
  it('leaves no row moved and no value written', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    expect(() =>
      ws.insertRows(2, [['written'], [{ text: 'bad link', hyperlink: '' }]]),
    ).toThrow();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([1, 2, 3, 4, 5].map((r) => back.getCell(r, 1).value)).toEqual([
      'r1',
      'r2',
      'r3',
      'r4',
      null,
    ]);
  });

  it('takes back the rows it had already written', async () => {
    // A table's header cells are the core's to write, so the second row
    // of this splice is refused — after the first was written and a row
    // was put in. Everything goes back, the inserted row included.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.core.addTable({
      name: 'T',
      ref: 'A2:B4',
      columns: [{ name: 'h1' }, { name: 'h2' }],
    });
    // A row told to use `General` beats the column's percentage, and the
    // sheet has to remember that again after the splice is turned down.
    ws.getRow(1).numFmt = 'General';
    ws.getColumn(3).numFmt = '0.00%';
    expect(() =>
      ws.spliceRows(1, 2, ['written'], ['new header'], ['added']),
    ).toThrow();
    ws.getCell('C1').value = 0.25;
    expect(ws.getCell('C1').numFmt).toBeUndefined();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([1, 2, 3, 4, 5].map((r) => back.getCell(r, 1).value)).toEqual([
      'r1',
      'h1',
      'r3',
      'r4',
      null,
    ]);
    expect(back.core.tables.map((t) => t.ref)).toEqual(['A2:B4']);
  });

  it('leaves the merged block sharing one format', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getCell('C1').value = 'm';
    ws.mergeCells('C1:C2');
    expect(() =>
      ws.spliceRows(3, 1, ['ok'], [{ text: 'bad', hyperlink: '' }]),
    ).toThrow();
    // A part put on one cell of the block still reaches the others.
    ws.getCell('C1').font = { italic: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('C2').font).toEqual({ italic: true });
    expect(back.core.merges).toEqual(['C1:C2']);
  });

  it('puts back a block the rows had grown into', async () => {
    // The insert grew this block, so the sheet let its group go; taking
    // the rows out again has to put the group back.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 5; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getCell('C2').value = 'm';
    ws.mergeCells('C2:C4');
    expect(() =>
      ws.spliceRows(3, 1, ['ok'], [{ text: 'bad', hyperlink: '' } as never]),
    ).toThrow();
    ws.getCell('C2').font = { italic: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['C2:C4']);
    expect(back.getCell('C3').font).toEqual({ italic: true });
  });

  it('leaves a block it wrote into sharing one format', async () => {
    // Here the refused splice writes the rows the block sits in, so the
    // cells had already left the group when the write was turned down.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getCell('C3').value = 'm';
    ws.mergeCells('C3:D4');
    // A whole-`style` assignment puts a cell out of the group, and that
    // is the state the refusal has to give back — not the group as it
    // was made.
    ws.getCell('D3').style = { font: { bold: true } };
    expect(() =>
      ws.spliceRows(3, 2, ['ok'], [{ text: 'bad', hyperlink: '' } as never]),
    ).toThrow();
    ws.getCell('C3').font = { italic: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('C4').font).toEqual({ italic: true });
    expect(back.getCell('D3').font).toEqual({ bold: true });
    expect(back.getCell('C3').value).toBe('m');
    expect(back.core.merges).toEqual(['C3:D4']);
  });

  it('leaves what a reference at the end of the sheet reads', async () => {
    // Putting rows in pushes a reference past the last row, where Excel
    // reads `#REF!` — and taking the rows out again does not bring it
    // back. That is why the whole write is tried before the move.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('B1').value = { formula: 'A1048576', result: 0 };
    expect(() =>
      ws.insertRow(2, [{ text: 'bad', hyperlink: '' } as never]),
    ).toThrow();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('B1').formula).toBe('A1048576');
    expect(back.rowCount).toBe(1);
  });

  it('does not move rows a delete would refuse to write over', () => {
    // Nothing brings deleted rows back, so the rows that stay are
    // written over once as a trial before the delete runs.
    const ws = new Workbook().addWorksheet('S');
    for (let r = 1; r <= 6; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.core.addTable({
      name: 'T',
      ref: 'A2:B3',
      columns: [{ name: 'h1' }, { name: 'h2' }],
    });
    // Row 2 is the table's header, which the core writes itself; row 5
    // is the one this splice would take away.
    expect(() => ws.spliceRows(2, 4, ['new header'], ['b'], ['c'])).toThrow();
    expect([1, 2, 3, 4, 5, 6].map((r) => ws.getCell(r, 1).value)).toEqual([
      'r1',
      'h1',
      'r3',
      'r4',
      'r5',
      'r6',
    ]);
    expect(ws.core.tables.map((t) => t.ref)).toEqual(['A2:B3']);
  });
});

describe('what the sheet remembers about its rows', () => {
  it('moves the formats a row was given', () => {
    const ws = sheet();
    // A row told to use `General` beats the column's percentage, and
    // that has to travel with the row (apps/docs/migration.md).
    ws.getRow(5).numFmt = 'General';
    ws.getRow(5).font = { bold: true };
    ws.getColumn(2).numFmt = '0.00%';
    ws.spliceRows(2, 0, ['a']);
    ws.getCell('B6').value = 0.25;
    expect(ws.getCell('B6').numFmt).toBeUndefined();
    expect(ws.getCell('B6').font).toEqual({ bold: true });
  });

  it('forgets the formats of a row that is gone', () => {
    const ws = sheet();
    ws.getRow(3).numFmt = 'General';
    ws.getRow(3).font = { bold: true };
    ws.getColumn(2).numFmt = '0.00%';
    ws.spliceRows(3, 1);
    ws.getCell('B3').value = 0.25;
    expect(ws.getCell('B3').numFmt).toBe('0.00%');
  });

  it('counts the rows again afterwards', () => {
    const ws = sheet();
    ws.getRow(20); // handed out, so the sheet counts it
    expect(ws.rowCount).toBe(20);
    ws.spliceRows(2, 0, ['a']);
    expect(ws.rowCount).toBe(21);
    ws.spliceRows(2, 1);
    expect(ws.rowCount).toBe(20);
    // A row handed out above the edit stays where it is.
    const other = sheet();
    other.getRow(3);
    other.spliceRows(5, 0, ['a']);
    expect(other.rowCount).toBe(9);
  });

  it('reads the moved cells again', () => {
    const ws = sheet();
    expect(ws.actualRowCount).toBe(8);
    ws.spliceRows(2, 2);
    expect(ws.actualRowCount).toBe(6);
    const rows: number[] = [];
    ws.eachRow((_row, number) => rows.push(number));
    expect(rows).toEqual([1, 2, 3, 4, 5, 6]);
    expect(ws.lastRow?.getCell(1).value).toBe('r8');
  });
});

describe('a sheet with something of everything on it', () => {
  function rich(): Workbook {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 8; r++) {
      ws.getCell(r, 1).value = `r${r}`;
      ws.getCell(r, 2).value = r;
    }
    ws.getRow(2).numFmt = 'General';
    ws.getRow(3).font = { bold: true };
    ws.getColumn(2).numFmt = '0.00%';
    ws.getCell('A4').font = { italic: true };
    ws.getCell('D2').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.getCell('E2').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getCell('F1').value = 'm';
    ws.mergeCells('F1:G1');
    ws.getCell('H6').value = { formula: 'B6*2', result: 0 };
    ws.core.addTable({
      name: 'T',
      ref: 'J2:K4',
      columns: [{ name: 'h1' }, { name: 'h2' }],
    });
    return wb;
  }
  const BAD = [{ text: 'bad', hyperlink: '' }] as never;
  type Setup = (ws: Worksheet) => void;
  const array: Setup = (ws) => {
    ws.core.cell('D5').value = {
      kind: 'formula',
      formula: 'ROW(D5:D7)',
      array: { ref: 'D5:D7' },
    };
  };
  // A group whose own text sits on the row the splice writes, with its
  // members below: emptying the anchor has to rewrite them.
  const shared: Setup = (ws) => {
    ws.getCell('I5').value = { formula: 'B5*2' };
    for (let r = 6; r <= 8; r++)
      ws.getCell(`I${r}`).value = { sharedFormula: 'I5' };
  };
  const note: Setup = (ws) => {
    ws.core.cell('H5').note = 'look here';
  };
  // A table whose totals row the splice writes: Excel reads those cells
  // from the table, so they are the table's and not the row's.
  // A merge the insert grows over, whose own cell holds part of an array
  // formula: the row the move makes room for writes through that cell,
  // which sits above the move, so neither check before the move sees it.
  const grown: Setup = (ws) => {
    ws.core.cell('N2').value = {
      kind: 'formula',
      formula: 'ROW(N2:N4)',
      array: { ref: 'N2:N4' },
    };
    ws.mergeCells('N4:N6');
    // A reference the insert would push off the end of the sheet: were
    // the move to run and be taken back, it would read `#REF!`.
    ws.getCell('O1').value = { formula: 'A1048576', result: 0 };
  };
  const totals: Setup = (ws) => {
    ws.core.addTable({
      name: 'Tot',
      ref: 'L3:M5',
      totalsRow: true,
      columns: [
        { name: 't1', totalsLabel: 'Total' },
        { name: 't2', totalsFunction: 'sum' },
      ],
    });
  };

  async function written(wb: Workbook): Promise<string> {
    return [...new Uint8Array(await wb.xlsx.writeBuffer())].join(',');
  }

  // The package is written the same way twice over, so a refusal that
  // left anything behind — a style entry, a `<row>`, a format put back
  // as the default rather than taken off — shows up here.
  it.each([
    [
      'one of the rows it put in',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, ['a'], ['b'], BAD),
      undefined,
    ],
    [
      'a row that stays where it is',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, BAD, ['b']),
      undefined,
    ],
    [
      'a row it only writes over',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, BAD),
      undefined,
    ],
    [
      'a row it writes before a delete',
      (ws: never) => (ws as Worksheet).spliceRows(5, 3, BAD),
      undefined,
    ],
    [
      'the delete itself',
      (ws: never) => (ws as Worksheet).spliceRows(5, 3, ['x']),
      array,
    ],
    [
      'a row holding a shared formula’s own text',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, BAD),
      shared,
    ],
    [
      'a row holding a note',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, BAD),
      note,
    ],
    [
      'a row a table reads its totals from',
      (ws: never) => (ws as Worksheet).spliceRows(5, 1, BAD),
      totals,
    ],
    [
      'a cell a merge that grew writes through',
      (ws: never) =>
        (ws as Worksheet).insertRow(5, [...Array<undefined>(13), 'z'] as never),
      grown,
    ],
  ])(
    'writes the same file after it turns down %s',
    async (_what, act, setup) => {
      const want = rich();
      if (setup) setup(want.getWorksheet('S')!);
      const got = rich();
      const ws = got.getWorksheet('S')!;
      if (setup) setup(ws);
      expect(() => act(ws as never)).toThrow();
      expect(await written(got)).toBe(await written(want));
    },
  );

  it('keeps a given formula as it was written', async () => {
    // The rows move first and the values go in after, so the move
    // rewrites what was on the sheet and not what is being put on it.
    const wb = rich();
    wb.getWorksheet('S')!.spliceRows(5, 3, [{ formula: 'A10', result: 0 }]);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A5').formula).toBe('A10');
  });

  it('asks the cell a merge would write through, before moving', async () => {
    // The value of a new row inside a merge the insert grows over goes
    // to that merge's own cell, above the move, which neither the rows
    // that stay nor the sheet standing in for the new rows holds. It is
    // asked on the sheet itself, so the move never runs.
    const wb = rich();
    const ws = wb.getWorksheet('S')!;
    grown(ws);
    expect(() =>
      ws.insertRow(5, [...Array<undefined>(13), 'z'] as never),
    ).toThrow(/array formula/);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['F1:G1', 'N4:N6']);
    expect(back.getCell('A5').value).toBe('r5');
    // Nothing moved, so the reference at the end of the sheet is whole.
    expect(back.getCell('O1').formula).toBe('A1048576');
  });

  it('writes through that cell when it can', async () => {
    const wb = rich();
    const ws = wb.getWorksheet('S')!;
    ws.mergeCells('N4:N6');
    ws.insertRow(5, [...Array<undefined>(13), 'z'] as never);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['F1:G1', 'N4:N7']);
    expect(back.getCell('N4').value).toBe('z');
  });

  it('keeps them for a plain row.values too', async () => {
    const wb = rich();
    const ws = wb.getWorksheet('S')!;
    totals(ws);
    ws.getRow(5).values = [undefined, undefined, undefined, 'x'];
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.tables[1]!.totals).toEqual([
      { label: 'Total' },
      { function: 'sum' },
    ]);
    expect(back.getCell('L5').value).toBe('Total');
  });

  it('keeps a table’s totals when it writes that row', async () => {
    // Excel reads the totals cells from the table, and the core only
    // lets the table write them, so emptying the row leaves them where
    // they are (apps/docs/migration.md). ExcelJS knows nothing of tables.
    const wb = rich();
    const ws = wb.getWorksheet('S')!;
    totals(ws);
    ws.spliceRows(5, 1, [undefined, undefined, undefined, 'x']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.tables.map((t) => t.totals)).toEqual([
      [undefined, undefined],
      [{ label: 'Total' }, { function: 'sum' }],
    ]);
    expect(back.getCell('D5').value).toBe('x');
  });
});

describe('the merged blocks a splice does not touch', () => {
  it('keeps the format they share, as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'm';
    ws.mergeCells('A1:B1');
    ws.insertRow(3, ['x']);
    ws.getCell('A1').font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS 4.4.0 gives `{bold: true}` for both (measured 2026-11-26).
    expect(back.getCell('A1').font).toEqual({ bold: true });
    expect(back.getCell('B1').font).toEqual({ bold: true });
  });

  it('moves the ones below with the rows, as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A5').value = 'm';
    ws.mergeCells('A5:B5');
    ws.insertRow(2, ['x']);
    ws.getCell('A6').font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A6:B6']);
    expect(back.getCell('B6').font).toEqual({ bold: true });
  });

  it('lets go of one the rows go into', async () => {
    // The merge grows, so the block is not the cells it was; the sheet
    // makes the group again when a merge is made, and a workbook read
    // back from a file has none either (apps/docs/migration.md).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'm';
    ws.mergeCells('A2:B4');
    ws.insertRow(3, []);
    ws.getCell('A2').font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['A2:B5']);
    expect(back.getCell('B2').font).toBeUndefined();
  });
});

describe('the formats of a row a splice writes', () => {
  it('start clean, as they do in ExcelJS', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getRow(2).font = { bold: true };
    ws.getCell('A2').font = { italic: true };
    ws.spliceRows(2, 1, ['new']);
    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS 4.4.0 gives `undefined` for both (measured 2026-11-26); a
    // plain `row.values =` keeps the row's own format there and here.
    expect(back.getCell('A2').value).toBe('new');
    expect(back.getCell('A2').font).toBeUndefined();
    expect(back.getRow(2).font).toBeUndefined();
  });

  it('still take their column’s, as they do in ExcelJS', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getColumn(2).numFmt = '0.00%';
    ws.getColumn(3).font = { bold: true };
    ws.getCell('B2').value = 0.1;
    ws.getCell('C2').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.spliceRows(2, 1, ['a', 0.25]);
    const back = (await reread(wb)).getWorksheet('S')!;
    // ExcelJS builds the row's cells afresh, so they show the column's
    // format; a cell the new values do not write is gone, link and all
    // (4.4.0 measured, 2026-11-26).
    expect(back.getCell('B2').numFmt).toBe('0.00%');
    expect(back.getCell('C2').value).toBeNull();
    expect(back.getCell('C2').hyperlink).toBeUndefined();
  });

  it('leave the rows that only move alone', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 4; r++) ws.getCell(r, 1).value = `r${r}`;
    ws.getRow(3).font = { bold: true };
    ws.getCell('A3').font = { italic: true };
    ws.spliceRows(2, 0, ['new']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getRow(4).font).toEqual({ bold: true });
    expect(back.getCell('A4').font).toEqual({ italic: true });
  });
});

describe('putting one row in', () => {
  it('gives the new row back, as ExcelJS does', () => {
    const ws = sheet();
    const row = ws.insertRow(2, ['a', 'b']);
    expect(row.number).toBe(2);
    expect(row.getCell(2).value).toBe('b');
    expect(ws.getCell('A3').value).toBe('r2');

    const rows = ws.insertRows(4, [['c'], ['d']]);
    expect(rows.map((r) => r.number)).toEqual([4, 5]);
    expect(ws.getCell('A4').value).toBe('c');
    expect(ws.getCell('A6').value).toBe('r3');
  });

  it('puts no rows in when it is given none', () => {
    const ws = sheet();
    expect(ws.insertRows(2, [])).toEqual([]);
    expect(ws.rowCount).toBe(8);
    expect(ws.getCell('A2').value).toBe('r2');
  });

  it('writes a row inside a merge on the merge’s own cell', () => {
    // The new row is inside the block, and a covered cell is written
    // through its top-left one — in ExcelJS too (apps/docs/migration.md).
    const ws = sheet();
    ws.getCell('C2').value = 'm';
    ws.mergeCells('C2:C4');
    ws.insertRow(3, [undefined, undefined, 'x']);
    expect(ws.core.merges).toEqual(['C2:C5']);
    expect(ws.getCell('C2').value).toBe('x');
    expect(ws.getCell('C3').value).toBe('x');
  });

  it('refuses a row past the last one a sheet has', () => {
    // ExcelJS hands back row 1,048,577 here and counts it, and nothing
    // can be written there afterwards (4.4.0 measured, 2026-11-26).
    const ws = new Workbook().addWorksheet('S');
    for (const call of [
      () => ws.insertRows(1_048_576, [[], []]),
      () => ws.insertRow(1_048_577, ['a']),
      () => ws.spliceRows(1_048_577, 1),
    ])
      expect(call).toThrow(/is no row of it/);
    expect(ws.rowCount).toBe(0);
    // The last row itself is one a splice may write.
    ws.insertRow(1_048_576, ['a']);
    expect(ws.getCell(1_048_576, 1).value).toBe('a');
  });

  it('refuses a row style there is no such of, writing nothing', () => {
    const ws = sheet();
    for (const style of ['x', '', 'iz', null as never]) {
      expect(() => ws.insertRow(2, ['a'], style)).toThrow(/a row style is/);
      expect(() => ws.insertRows(2, [['a']], style)).toThrow(/a row style is/);
      expect(() => ws.addRow(['a'], style)).toThrow(/a row style is/);
      expect(() => ws.addRows([['a']], style)).toThrow(/a row style is/);
    }
    expect(ws.rowCount).toBe(8);
    // A new row takes no formatting, which is ExcelJS's own default.
    ws.getRow(1).font = { bold: true };
    ws.insertRow(2, ['a'], 'n');
    expect(ws.getCell('A2').font).toBeUndefined();
  });
});

// Every answer here is ExcelJS's own (4.4.0 measured, 2027-01-02).
describe('the row style of a row put in', () => {
  /** A row bold all over but for B1 and the empty C1, over a plain one. */
  function styled(): Worksheet {
    const ws = new Workbook().addWorksheet('S');
    ws.getColumn(4).font = { size: 33 };
    ws.addRow([1, 2, null, 4]);
    ws.addRow([5, 6]);
    ws.getRow(1).font = { bold: true };
    ws.getRow(1).height = 21;
    ws.getCell('B1').font = { italic: true };
    ws.getCell('C1').font = { underline: true };
    ws.getCell('A2').font = { size: 8 };
    ws.getRow(2).height = 50;
    return ws;
  }
  const fonts = (ws: Worksheet, row: number) =>
    [1, 2, 3, 4, 5].map((col) => ws.getCell(row, col).font);
  const bold = { bold: true };

  it('takes the format and the height of the row above', () => {
    const ws = styled();
    const row = ws.insertRow(2, ['a', 'b', 'c', 'd', 'e'], 'i');
    expect([row.height, row.font]).toEqual([21, bold]);
    expect(fonts(ws, 2)).toEqual([
      bold,
      { italic: true },
      undefined,
      bold,
      undefined,
    ]);
    // The copy is the new row's own.
    ws.getCell('A2').font = { size: 5 };
    expect(ws.getCell('A1').font).toEqual(bold);
  });

  it('takes it from the empty cells too with a +', () => {
    const ws = styled();
    ws.insertRow(2, ['a', 'b', 'c'], 'i+');
    expect(fonts(ws, 2).slice(0, 3)).toEqual([
      bold,
      { italic: true },
      { underline: true },
    ]);
  });

  it('takes it from the row below', () => {
    const ws = styled();
    const row = ws.insertRow(2, ['a', 'b'], 'o');
    expect([row.height, row.font]).toEqual([50, undefined]);
    expect(fonts(ws, 2).slice(0, 2)).toEqual([{ size: 8 }, undefined]);
  });

  it('gives each of several rows the one above, or its own one below', () => {
    const heights = (pos: number, style: string) => {
      const ws = new Workbook().addWorksheet('S');
      for (let row = 1; row < 5; row++) {
        ws.addRow([row]);
        ws.getRow(row).height = row * 10;
      }
      ws.insertRows(pos, [['x'], ['y'], ['z']], style);
      return [1, 2, 3, 4, 5, 6, 7].map((row) => ws.getRow(row).height);
    };
    expect(heights(2, 'o')).toEqual([10, 20, 30, 40, 20, 30, 40]);
    expect(heights(3, 'i+')).toEqual([10, 20, 20, 20, 20, 30, 40]);
  });

  it('takes none where the sheet has no such row', () => {
    const ws = styled();
    expect(ws.insertRow(1, ['a'], 'i').height).toBeUndefined();
    expect(ws.insertRow(9, ['a'], 'i').height).toBeUndefined();
    expect(ws.insertRow(12, ['a'], 'o+').height).toBeUndefined();
  });

  it('adds rows after the last one in its format, never the one below', () => {
    const ws = styled();
    const rows = ws.addRows([['a'], ['b']], 'i');
    expect(rows.map((row) => row.height)).toEqual([50, 50]);
    expect(rows.map((row) => row.getCell(1).font)).toEqual([
      { size: 8 },
      { size: 8 },
    ]);
    expect(ws.addRow(['c'], 'o').height).toBeUndefined();
  });

  it('takes the format of a block', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addRow(['m', null, 3]);
    ws.mergeCells('A1:B1');
    ws.getCell('A1').font = bold;
    ws.addRow(['x'], 'i');
    expect([ws.getCell('A2').font, ws.getCell('B2').font]).toEqual([
      bold,
      bold,
    ]);
    ws.mergeCells('C2:C4');
    ws.getCell('C2').font = { size: 7 };
    ws.getCell('C2').value = 'block';
    ws.insertRow(3, ['y'], 'i');
    expect(ws.getCell('C3').master.address).toBe('C2');
    expect(ws.getCell('C3').font).toEqual({ size: 7 });
  });

  it('keeps what it took in the file', async () => {
    const ws = styled();
    ws.insertRow(2, ['a', 'b'], 'i');
    const back = new Workbook();
    await back.xlsx.load(await ws.workbook.xlsx.writeBuffer());
    const sheet = back.getWorksheet('S')!;
    expect(sheet.getRow(2).height).toBe(21);
    expect(fonts(sheet, 2).slice(0, 2)).toEqual([bold, { italic: true }]);
    // And from a row that was read from one.
    sheet.insertRow(3, ['c'], 'i');
    expect([sheet.getRow(3).height, sheet.getRow(3).font]).toEqual([21, bold]);
    expect(fonts(sheet, 3).slice(0, 2)).toEqual([bold, { italic: true }]);
  });
});
