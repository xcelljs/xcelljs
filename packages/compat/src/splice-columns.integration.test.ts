/**
 * Putting columns in and taking them out, against what ExcelJS 4.4.0 gave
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

function sheet(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  for (let r = 1; r <= 4; r++)
    for (let c = 1; c <= 6; c++)
      ws.getCell(r, c).value = `${String.fromCharCode(64 + c)}${r}`;
  return wb;
}

/**
 * One part of a written package, as text. The core keeps its zip reader to
 * itself, and this only has to find one entry: walk the local headers and
 * inflate the one that matches.
 */
async function partOf(
  bytes: ArrayBuffer | Uint8Array,
  name: string,
): Promise<string> {
  const { inflateRawSync } = await import('node:zlib');
  const zip = Buffer.from(
    bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes),
  );
  for (let at = 0; at + 30 <= zip.length;) {
    if (zip.readUInt32LE(at) !== 0x04034b50) break;
    const method = zip.readUInt16LE(at + 8);
    const size = zip.readUInt32LE(at + 18);
    const nameLength = zip.readUInt16LE(at + 26);
    const extraLength = zip.readUInt16LE(at + 28);
    const found = zip.toString('utf8', at + 30, at + 30 + nameLength);
    const from = at + 30 + nameLength + extraLength;
    if (found === name) {
      const data = zip.subarray(from, from + size);
      return (method === 0 ? data : inflateRawSync(data)).toString('utf8');
    }
    at = from + size;
  }
  throw new Error(`no ${name} in the package`);
}

function row(ws: Worksheet, number: number, to: number): unknown[] {
  const values: unknown[] = [];
  for (let c = 1; c <= to; c++) values.push(ws.getCell(number, c).value);
  return values;
}

describe('splicing columns', () => {
  it('replaces columns, as an array splice does', () => {
    const ws = sheet().getWorksheet('S')!;
    ws.spliceColumns(3, 1, ['x1', 'x2', 'x3', 'x4'], ['y1', 'y2', 'y3', 'y4']);
    // ExcelJS gave exactly this.
    expect(row(ws, 1, 7)).toEqual(['A1', 'B1', 'x1', 'y1', 'D1', 'E1', 'F1']);
    expect(row(ws, 3, 7)).toEqual(['A3', 'B3', 'x3', 'y3', 'D3', 'E3', 'F3']);
  });

  it('takes columns out, puts columns in, and does neither', () => {
    const out = sheet().getWorksheet('S')!;
    out.spliceColumns(2, 2);
    expect(row(out, 1, 5)).toEqual(['A1', 'D1', 'E1', 'F1', null]);

    const into = sheet().getWorksheet('S')!;
    into.spliceColumns(2, 0, ['n1', 'n2', 'n3', 'n4']);
    expect(row(into, 1, 4)).toEqual(['A1', 'n1', 'B1', 'C1']);

    // As many in as out: nothing moves, the columns are written over.
    const same = sheet().getWorksheet('S')!;
    same.spliceColumns(2, 2, ['n1', 'n2', 'n3', 'n4']);
    expect(row(same, 1, 4)).toEqual(['A1', 'n1', 'D1', 'E1']);
  });

  it('reads the values by row, from the first', () => {
    // A column is given as its values down the rows, index 0 being row 1
    // — not the sparse-array rule `column.values` follows. A hole is an
    // empty cell, and a column shorter than the sheet leaves the rest
    // empty (4.4.0 measured, 2026-11-26).
    const ws = sheet().getWorksheet('S')!;
    const sparse: (string | undefined)[] = [];
    sparse[1] = 'second';
    ws.spliceColumns(2, 0, ['only-row-1'], sparse);
    expect([1, 2, 3].map((r) => ws.getCell(r, 2).value)).toEqual([
      'only-row-1',
      null,
      null,
    ]);
    expect([1, 2, 3].map((r) => ws.getCell(r, 3).value)).toEqual([
      null,
      'second',
      null,
    ]);
  });

  it('writes past the last row the sheet has, where ExcelJS drops it', () => {
    // ExcelJS writes a column only as far down as the rows it already
    // holds, so the rest of what it was handed is silently lost (4.4.0
    // measured, 2026-11-26): a sheet with one row keeps only the first
    // value. Compat writes them all — the cells have a place to go.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a1';
    ws.spliceColumns(2, 0, ['r1', 'r2', 'r3']);
    expect([1, 2, 3].map((r) => ws.getCell(r, 2).value)).toEqual([
      'r1',
      'r2',
      'r3',
    ]);
  });

  it('refuses a start or a count that is no column', () => {
    const ws = sheet().getWorksheet('S')!;
    for (const [start, count] of [
      [0, 1],
      [1.5, 1],
      [1, -1],
      [1, 1.5],
    ])
      expect(() => ws.spliceColumns(start!, count!)).toThrow(
        /must be a whole number/,
      );
    // ExcelJS says "16385 is out of bounds" here; compat says the same
    // thing in its own words, before anything moves.
    expect(() => ws.spliceColumns(16_384, 0, ['x'], ['y'])).toThrow(
      /is no column of it/,
    );
    expect(row(ws, 1, 6)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1', 'F1']);
  });
});

describe('what reads the columns that move', () => {
  it('follows them, where ExcelJS leaves it behind', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('B1').value = { formula: 'E1&"!"', result: '' };
    ws.getCell('E2').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.mergeCells('D1:E1');
    ws.spliceColumns(3, 1, ['x1', 'x2', 'x3', 'x4'], ['y1', 'y2', 'y3', 'y4']);

    const back = (await reread(wb)).getWorksheet('S')!;
    // One column went out and two came in, so what sat at E is at F.
    // ExcelJS wrote `E1&"!"` unchanged, left the rule on E2 and kept the
    // merge at D1:E1.
    expect(back.getCell('B1').formula).toBe('F1&"!"');
    expect(back.getCell('F2').dataValidation).toEqual({
      type: 'list',
      formulae: ['"a,b"'],
    });
    expect(back.getCell('E2').dataValidation).toBeUndefined();
    expect(back.core.merges).toEqual(['E1:F1']);
  });

  it('asks the columns it is given about each other', async () => {
    // Each of these is a value the sheet would take on its own: an array
    // formula over two columns, and a plain value in the second of them.
    // Together they are not, and nothing may move before that is known.
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    expect(() =>
      ws.spliceColumns(
        2,
        1,
        [
          {
            formula: 'COLUMN(B1:C1)',
            result: 0,
            shareType: 'array',
            ref: 'B1:C1',
          } as never,
        ],
        ['plain'],
      ),
    ).toThrow(/array formula/);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(row(back, 1, 7)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1', 'F1', null]);
  });

  it('says so when the columns cannot move', () => {
    const ws = sheet().getWorksheet('S')!;
    ws.core.cell('B2').value = {
      kind: 'formula',
      formula: 'COLUMN(B2:D2)',
      array: { ref: 'B2:D2' },
    };
    expect(() => ws.spliceColumns(3, 1)).toThrow(/array formula/);
    expect(row(ws, 1, 6)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1', 'F1']);
  });
});

describe('what a spliced column keeps', () => {
  it('starts with no format, header, key, width or outline of its own', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    for (const c of [2, 3]) {
      ws.getColumn(c).width = 20 + c;
      ws.getColumn(c).hidden = true;
      ws.getColumn(c).outlineLevel = 1;
      ws.getColumn(c).numFmt = '0.00%';
      ws.getColumn(c).key = `k${c}`;
    }
    ws.spliceColumns(2, 1, ['n1', 'n2', 'n3', 'n4']);
    // What column 3 carried moved to column 3's new place with it, and
    // the column written over starts bare — ExcelJS clears the same
    // things and leaves `hidden` behind, which compat does too (4.4.0
    // measured, 2026-11-26).
    const read = (sheetAt: Worksheet, c: number) => ({
      width: sheetAt.getColumn(c).width,
      hidden: sheetAt.getColumn(c).hidden,
      outline: sheetAt.getColumn(c).outlineLevel,
      numFmt: sheetAt.getColumn(c).numFmt,
      key: sheetAt.getColumn(c).key,
    });
    expect(read(ws, 2)).toEqual({
      // A hidden column with no width of its own is written at the
      // sheet's default width, so that Excel does not draw it zero-wide
      // once it is shown again — but nobody asked for that width, so
      // there is none to read. ExcelJS reads its own default, 9, here
      // and `undefined` for a column it only hid; both are "no width of
      // its own" to everything that measures against one.
      width: undefined,
      hidden: true,
      outline: 0,
      numFmt: undefined,
      key: undefined,
    });
    expect(read(ws, 3)).toEqual({
      width: 23,
      hidden: true,
      outline: 1,
      numFmt: '0.00%',
      key: 'k3',
    });
    expect(ws.getColumnKey('k3')?.number).toBe(3);
    expect(ws.getColumnKey('k2')).toBeUndefined();
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getColumn(3).numFmt).toBe('0.00%');
  });

  it('takes the links of the cells it writes over with them', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('C2').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.spliceColumns(3, 1, ['x1']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('C1').value).toBe('x1');
    expect(back.getCell('C2').value).toBeNull();
    expect(back.getCell('C2').hyperlink).toBeUndefined();
  });

  it('lets the row’s format show, where ExcelJS writes an empty one', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getColumn(3).numFmt = '0.00%';
    ws.getCell('C2').font = { italic: true };
    ws.getRow(2).font = { bold: true };
    ws.spliceColumns(3, 1, ['x1', 'x2', 'x3', 'x4']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getColumn(3).numFmt).toBeUndefined();
    // ExcelJS writes a format of its own on every cell it splices, so
    // C2 came back with no font although row 2 is bold — one cell of a
    // bold row drawn plain. The cell has none of its own here, so the
    // row's shows, as Excel has it.
    expect(back.getCell('C2').font).toEqual({ bold: true });
    expect(back.getRow(2).font).toEqual({ bold: true });
  });
});

describe('when a column write is turned down', () => {
  function rich(): Workbook {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getColumn(2).width = 22;
    ws.getColumn(2).key = 'k2';
    ws.getColumn(3).numFmt = '0.00%';
    ws.getCell('D2').value = { text: 'go', hyperlink: 'https://example.com' };
    ws.getCell('E2').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getCell('C4').value = 'm';
    ws.mergeCells('C4:D4');
    ws.core.addTable({
      name: 'Tbl',
      ref: 'H1:I4',
      totalsRow: true,
      columns: [
        { name: 'h1', totalsLabel: 'Total' },
        { name: 'h2', totalsFunction: 'sum' },
      ],
    });
    return wb;
  }
  const BAD = [{ text: 'bad', hyperlink: '' }] as never;
  type Setup = (ws: Worksheet) => void;

  async function written(wb: Workbook): Promise<string> {
    return [...new Uint8Array(await wb.xlsx.writeBuffer())].join(',');
  }

  // Each case prepares the sheet and then splices it, so what it sets up
  // is part of what has to come back.
  const cases: [string, (ws: Worksheet) => void, Setup | undefined][] = [
    [
      'one of the columns it put in',
      (ws) => ws.spliceColumns(3, 1, ['a'], BAD),
      undefined,
    ],
    [
      'a column that stays where it is',
      (ws) => ws.spliceColumns(3, 1, BAD, ['b']),
      undefined,
    ],
    [
      'a column it only writes over',
      (ws) => ws.spliceColumns(3, 1, BAD),
      undefined,
    ],
    [
      'a column it writes before a delete',
      (ws) => ws.spliceColumns(3, 3, BAD),
      undefined,
    ],
    [
      'a column a table reads its header from',
      (ws) => ws.spliceColumns(8, 1, [BAD[0]] as never),
      undefined,
    ],
    [
      'a column of its own with a width and a key',
      (ws) => ws.spliceColumns(2, 1, BAD),
      undefined,
    ],
    [
      'a new column a table would grow over',
      (ws) => ws.spliceColumns(9, 0, ['x']),
      undefined,
    ],
    [
      'a new column landing on a table’s totals row',
      (ws) => ws.spliceColumns(9, 0, [undefined, undefined, undefined, 'z']),
      undefined,
    ],
    [
      'the delete itself',
      (ws) => ws.spliceColumns(3, 3, ['a']),
      (ws) => {
        ws.core.cell('E1').value = {
          kind: 'formula',
          formula: 'COLUMN(E1:G1)',
          array: { ref: 'E1:G1' },
        };
      },
    ],
    [
      'the cell a merge that grew writes through',
      (ws) => ws.spliceColumns(5, 0, [undefined, undefined, 'z']),
      (ws) => {
        ws.core.cell('B3').value = {
          kind: 'formula',
          formula: 'COLUMN(B3:D3)',
          array: { ref: 'B3:D3' },
        };
        ws.mergeCells('D3:F3');
      },
    ],
  ];

  // Each case may prepare the sheet first, and what it prepares is part
  // of what has to come back.
  it.each(cases)(
    'writes the same file after it turns down %s',
    async (_what, act, setup) => {
      const want = rich();
      setup?.(want.getWorksheet('S')!);
      const got = rich();
      const ws = got.getWorksheet('S')!;
      setup?.(ws);
      expect(() => act(ws)).toThrow();
      expect(await written(got)).toBe(await written(want));
    },
  );

  it('asks the cell a merge would write through, before moving', async () => {
    // A merge the insert grows over is written on its own left-hand
    // cell, which the move leaves where it is, so the value for the new
    // column goes there — a cell the sheet standing in for the new
    // columns never sees. Here that cell is part of an array formula,
    // which only its anchor may change.
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.core.cell('B4').value = {
      kind: 'formula',
      formula: 'COLUMN(B4:D4)',
      array: { ref: 'B4:D4' },
    };
    ws.mergeCells('D4:F4');
    expect(() =>
      ws.spliceColumns(5, 0, [undefined, undefined, undefined, 'z']),
    ).toThrow(/array formula/);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['D4:F4']);
    expect(back.getCell('E1').value).toBe('E1');
  });

  it('writes through that cell when it can', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.mergeCells('D4:F4');
    ws.spliceColumns(5, 0, [undefined, undefined, undefined, 'z']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['D4:G4']);
    expect(back.getCell('D4').value).toBe('z');
  });

  it('writes a table that reads no row from itself', async () => {
    // A table without a header row, and without a totals row, owns none
    // of its cells, so a column may be written over one of its columns
    // and a new column may land inside it.
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    for (let r = 1; r <= 3; r++) {
      ws.getCell(r, 11).value = `k${r}`;
      ws.getCell(r, 12).value = `l${r}`;
    }
    ws.core.addTable({
      name: 'Bare',
      ref: 'K1:L3',
      headerRow: false,
      columns: [{ name: 'c1' }, { name: 'c2' }],
    });
    ws.spliceColumns(12, 1, ['n1', 'n2', 'n3']);
    ws.spliceColumns(12, 0, ['m1', 'm2', 'm3']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.tables[0]!.ref).toBe('K1:M3');
    expect([11, 12, 13].map((c) => back.getCell(1, c).value)).toEqual([
      'k1',
      'm1',
      'n1',
    ]);
  });

  it('keeps a table’s header when it writes that column', async () => {
    const wb = rich();
    const ws = wb.getWorksheet('S')!;
    ws.spliceColumns(8, 1, [undefined, 'x']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.tables[0]!.columns).toEqual(['h1', 'h2']);
    expect(back.getCell('H1').value).toBe('h1');
    expect(back.getCell('H2').value).toBe('x');
  });
});

describe('what the sheet remembers about its columns', () => {
  it('moves the merged blocks that share a format', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('E1').value = 'm';
    ws.mergeCells('E1:F1');
    ws.spliceColumns(2, 0, ['n']);
    ws.getCell('F1').font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['F1:G1']);
    expect(back.getCell('G1').font).toEqual({ bold: true });
  });

  it('lets go of one the columns go into', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('C1').value = 'm';
    ws.mergeCells('C1:E1');
    ws.spliceColumns(4, 0, ['n']);
    ws.getCell('C1').font = { bold: true };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.core.merges).toEqual(['C1:F1']);
    expect(back.getCell('D1').font).toBeUndefined();
  });

  it('forgets the key of a column pushed past the last one', () => {
    // The sheet ends at XFD, so a column written there has nowhere to go.
    const ws = sheet().getWorksheet('S')!;
    ws.getColumn(16_384).key = 'end';
    ws.getColumn(16_383).key = 'last-but-one';
    ws.spliceColumns(2, 0, ['x']);
    expect(ws.getColumnKey('end')).toBeUndefined();
    expect(ws.getColumnKey('last-but-one')?.number).toBe(16_384);
  });

  it('keeps a column hidden by its width alone', async () => {
    // A column stored zero-wide is hidden by that, with no flag of its
    // own, so taking the width off would show it again.
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getColumn(2).width = 0;
    expect(ws.getColumn(2).hidden).toBe(true);
    ws.spliceColumns(2, 1, ['new']);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getColumn(2).hidden).toBe(true);
    expect(back.getCell('B1').value).toBe('new');
  });

  it('forgets the keys of a column that is gone', () => {
    const ws = sheet().getWorksheet('S')!;
    ws.getColumn(2).key = 'k2';
    ws.getColumn(4).key = 'k4';
    ws.spliceColumns(2, 1);
    expect(ws.getColumnKey('k2')).toBeUndefined();
    expect(ws.getColumnKey('k4')?.number).toBe(3);
  });
});

describe('what only a file can hold', () => {
  async function ranges(): Promise<Workbook> {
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
    return wb;
  }
  const LONG = 'y'.repeat(32_768);

  it('grows a hyperlink over a range the columns go into', async () => {
    // A link over `A1:C1` is the range's, not each cell's: writing a
    // value into one of its cells leaves it, as Excel does, and the
    // insert grows the range.
    const wb = await ranges();
    const ws = wb.getWorksheet(1)!;
    ws.spliceColumns(2, 0, ['new']);
    const back = (await reread(wb)).getWorksheet(1)!;
    expect(back.core.hyperlinks).toEqual([
      { ref: 'A1:D1', url: 'https://example.com' },
      { ref: 'G1:G3', url: 'https://example.com' },
    ]);
    expect(back.getCell('B1').value).toEqual({
      text: 'new',
      hyperlink: 'https://example.com',
    });
    expect(back.getCell('C1').value).toEqual({
      text: 'b1',
      hyperlink: 'https://example.com',
    });
  });

  it('refuses a value bringing its own link into that range', async () => {
    // The new column lands inside the link's range once it has grown,
    // and a link on a range is the range's; the sheet standing in for
    // the new columns has no range to see.
    const wb = await ranges();
    const ws = wb.getWorksheet(1)!;
    // The first column's link is at row 2, which the range does not
    // cover, and its first row is left empty; the second column's is at
    // row 1, which it does.
    expect(() =>
      ws.spliceColumns(
        2,
        0,
        [undefined, { text: 'x', hyperlink: 'https://other.example' } as never],
        [{ text: 'y', hyperlink: 'https://other.example' } as never],
      ),
    ).toThrow(/can only be changed as a whole/);
    const back = (await reread(wb)).getWorksheet(1)!;
    expect(back.core.hyperlinks).toEqual([
      { ref: 'A1:C1', url: 'https://example.com' },
      { ref: 'F1:F3', url: 'https://example.com' },
    ]);
    expect(back.getCell('B1').value).toEqual({
      text: 'b1',
      hyperlink: 'https://example.com',
    });
  });

  it('writes a plain value into the range, where ExcelJS loses the link', async () => {
    // ExcelJS reads such a link as nothing at all — `B1.value` is the
    // plain string — and writes the file back with no `<hyperlinks>` at
    // all, so the link is gone (4.4.0 measured, 2026-11-27).
    const wb = await ranges();
    const ws = wb.getWorksheet(1)!;
    ws.getCell('B1').value = 'plain';
    const back = (await reread(wb)).getWorksheet(1)!;
    expect(back.core.hyperlinks).toEqual([
      { ref: 'A1:C1', url: 'https://example.com' },
      { ref: 'F1:F3', url: 'https://example.com' },
    ]);
    expect(back.getCell('B1').value).toEqual({
      text: 'plain',
      hyperlink: 'https://example.com',
    });
  });

  it('puts back what it cannot read out of a cell', async () => {
    // A comment inside `<f>` is no part of the formula, and a `<col>`
    // width with no `customWidth` is not the same as one with it. A
    // refused splice has to put both back as they were.
    const wb = await ranges();
    const ws = wb.getWorksheet(1)!;
    expect(() => ws.spliceColumns(2, 1, ['x'], [LONG])).toThrow(/32767/);
    const written = await wb.xlsx.writeBuffer();
    const sheet = await partOf(written, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f>A2<!-- kept -->+1</f>');
    expect(sheet).toContain('<col min="2" max="2" width="20" bestFit="1"/>');
  });
});
