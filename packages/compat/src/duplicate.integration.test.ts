/**
 * Duplicating a row and splicing one, against what ExcelJS 4.4.0 did
 * for the same code (measured 2026-11-29).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

/** Everything the workbook writes, to compare one write with another. */
async function wholeOf(wb: Workbook): Promise<string> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  return [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** A sheet of three columns and five rows, with something on row 2. */
function sheet(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  for (let r = 1; r <= 5; r++)
    for (const c of ['A', 'B', 'C']) ws.getCell(`${c}${r}`).value = `${c}${r}`;
  ws.getCell('B2').value = { formula: 'A2&"!"', result: 'A2!' };
  ws.getCell('C2').value = { text: 'go', hyperlink: 'https://example.com' };
  ws.getCell('A2').note = 'a note';
  ws.getCell('A2').font = { bold: true };
  ws.getRow(2).height = 33;
  return wb;
}

/** What a row shows: values, with a mark for bold and for a note. */
function row(wb: Workbook, number: number): string {
  const ws = wb.getWorksheet('S')!;
  return ['A', 'B', 'C']
    .map((c) => {
      const cell = ws.getCell(`${c}${number}`);
      const value = cell.value;
      const text =
        value === null
          ? '.'
          : typeof value === 'object'
            ? ((value as { formula?: string }).formula ??
              ((value as { hyperlink?: string }).hyperlink ? 'link' : '?'))
            : String(value);
      return `${text}${cell.font?.bold ? '*' : ''}${cell.note ? 'n' : ''}`;
    })
    .join(',');
}

describe('duplicating a row', () => {
  it('copies its values, its height and its formats', () => {
    const wb = sheet();
    wb.getWorksheet('S')!.duplicateRow(2, 1, true);
    // ExcelJS copies the values, the row's height and the format of the
    // row and of each cell — but not the note, which stays on the row it
    // was on (measured 4.4.0, 2026-11-29).
    expect(row(wb, 2)).toBe('A2*n,A2&"!",link');
    expect(row(wb, 3)).toBe('A2*,A2&"!",link');
    expect(row(wb, 4)).toBe('A3,B3,C3');
    expect(
      [2, 3].map((number) => wb.getWorksheet('S')!.getRow(number).height),
    ).toEqual([33, 33]);
  });

  it('writes over the rows below it unless told to insert', () => {
    const wb = sheet();
    // The README's own example says so: "it will replace rows 'Two' and
    // 'Three'". Its text gives `insert = true` as the default, and its
    // code gives `false`; the code is what runs.
    wb.getWorksheet('S')!.duplicateRow(2, 2);
    expect(row(wb, 3)).toBe('A2*,A2&"!",link');
    expect(row(wb, 4)).toBe('A2*,A2&"!",link');
    expect(row(wb, 5)).toBe('A5,B5,C5');
  });

  it('copies a formula that reads where the insert has moved it', () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A2').value = { formula: 'A5', result: 'A5' };
    ws.duplicateRow(2, 1, true);
    // Row 5 moved down, so the row being copied now reads A6 — and the
    // copy says the same. ExcelJS leaves both reading A5, which is
    // nothing the sheet holds any more (measured 4.4.0, 2026-11-29).
    expect(row(wb, 2)).toBe('A6*n,A2&"!",link');
    expect(row(wb, 3)).toBe('A6*,A2&"!",link');
    expect((ws.getCell('A2').value as { formula: string }).formula).toBe('A6');
    expect((ws.getCell('A3').value as { formula: string }).formula).toBe('A6');
  });

  it('takes the merges below it with it, where ExcelJS loses them', () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.mergeCells('B4:C4');
    ws.duplicateRow(2, 1, true);
    // ExcelJS's own copy left `B4:C4` as `B4` — a merge of one cell,
    // which is no merge (measured 4.4.0, 2026-11-29).
    expect(ws.core.merges).toEqual(['B5:C5']);
  });

  it('copies the format of the row itself', () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getRow(2).font = { italic: true };
    ws.duplicateRow(2, 1, true);
    expect(ws.getRow(3).font).toEqual({ italic: true });
    // And a row with no format of its own gives none.
    ws.duplicateRow(4, 1, true);
    expect(ws.getRow(5).font).toBeUndefined();
  });

  it('keeps the value of a merge the insert grows over', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'merged';
    ws.getCell('B1').value = 'beside';
    ws.mergeCells('A1:A3');
    ws.duplicateRow(1, 1, true);
    // A merged block is one cell wearing several, and a row written
    // inside it writes that cell: the row being copied is that cell
    // here, so the copies go in with the move rather than after it.
    expect(ws.core.merges).toEqual(['A1:A4']);
    expect(ws.getCell('A1').value).toBe('merged');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('A1').value).toBe('merged');
  });

  it('keeps the formula of a merge the insert grows over', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'B4', result: 'x' };
    ws.getCell('B4').value = 'target';
    ws.mergeCells('A1:A3');
    ws.duplicateRow(1, 1, true);
    // The insert moves what the master reads down a row and rewrites
    // the formula to follow it; the copies are read from the row before
    // that, so the master is taken down over the write and put back.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const sheetBack = back.getWorksheet('S')!;
    expect(sheetBack.getCell('A1').value).toMatchObject({ formula: 'B5' });
    expect(sheetBack.getCell('B5').value).toBe('target');
  });

  it('says what it cannot duplicate', () => {
    const ws = sheet().getWorksheet('S')!;
    expect(() => ws.duplicateRow(9)).toThrow(/this sheet has no row 9/);
    expect(() => ws.duplicateRow(0)).toThrow(/row/);
    expect(() => ws.duplicateRow(2, 0)).toThrow(/count/);
    expect(() => ws.duplicateRow(2, 1, 'yes' as never)).toThrow(
      /insert must be true or false/,
    );
  });
});

describe('a duplicate the sheet turns down', () => {
  it('leaves the file as it was, whichever way it was asked', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'keep';
    ws.getCell('A2').value = 'source';
    ws.addTable({
      name: 'T',
      ref: 'A3',
      totalsRow: true,
      columns: [{ name: 'head' }, { name: 'b', totalsRowFunction: 'sum' }],
      rows: [[1, 2]],
    });
    const before = await wholeOf(wb);
    // Writing over the table's header row is turned down, and the rows
    // it had already emptied to make way come back.
    expect(() => ws.duplicateRow(2, 3)).toThrow(/table header/);
    expect(await wholeOf(wb)).toBe(before);
    expect(ws.getCell('A4').value).toBe(1);
  });

  it('leaves the file as it was when an insert cannot be made', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = 2;
    ws.getCell('B1').value = {
      formula: 'SUM(A1:A2)',
      result: 3,
      shareType: 'array',
      ref: 'B1:B2',
    };
    const before = await wholeOf(wb);
    // The insert would cut the array formula in two, and nothing has
    // been written by the time that is known.
    expect(() => ws.duplicateRow(1, 1, true)).toThrow(/array formula/);
    expect(await wholeOf(wb)).toBe(before);
  });

  it('copies a gradient fill, which the copy goes through the core for', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.core.cell('A1').style = {
      fill: {
        type: 'gradient',
        degree: 0,
        stops: [{ position: 0, color: { rgb: 'FFFF0000' } }],
      },
    };
    ws.duplicateRow(1, 1, true);
    expect(ws.getCell('A2').fill).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 0,
      stops: [{ position: 0, color: { argb: 'FFFF0000' } }],
    });
  });

  it('counts one copy where ExcelJS counts one and forgets the formats', () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    // `new Array(undefined)` gives ExcelJS one copy and a format loop
    // that never runs, so its copy has no format at all (measured
    // 4.4.0, 2026-11-29). A duplicate here is a duplicate.
    ws.duplicateRow(2);
    expect(row(wb, 3)).toBe('A2*,A2&"!",link');
    expect(ws.getRow(3).height).toBe(33);
  });
});

describe('splicing a row', () => {
  /** One row of four cells, with a note, a format and a link. */
  function line(): Workbook {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (const c of ['A', 'B', 'C', 'D']) ws.getCell(`${c}1`).value = c;
    ws.getCell('C1').note = 'on C';
    ws.getCell('C1').font = { bold: true };
    ws.getCell('D1').value = { text: 'go', hyperlink: 'https://example.com' };
    return wb;
  }

  const shown = (wb: Workbook): string =>
    ['A', 'B', 'C', 'D', 'E']
      .map((c) => {
        const cell = wb.getWorksheet('S')!.getCell(`${c}1`);
        const value = cell.value;
        const text =
          value === null
            ? '.'
            : typeof value === 'object'
              ? 'link'
              : String(value);
        return `${text}${cell.font?.bold ? '*' : ''}${cell.note ? 'n' : ''}`;
      })
      .join(',');

  it('moves what each cell holds along, and nothing else', async () => {
    const wb = line();
    wb.getWorksheet('S')!.getRow(1).splice(1, 0, 'X');
    // The value, the format and the note go with the cell; ExcelJS moves
    // the same three (measured 4.4.0, 2026-11-29).
    expect(shown(wb)).toBe('X,A,B,C*n,link');
    // The link went with its value, and the file says so: the cell it
    // was on holds none any more.
    const xml = (await partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      'xl/worksheets/sheet1.xml',
    ))!;
    expect(/<hyperlinks>.*<\/hyperlinks>/.exec(xml)![0]).toMatch(
      /^<hyperlinks><hyperlink ref="E1"[^>]*\/><\/hyperlinks>$/,
    );
  });

  it('takes cells out and closes the gap', () => {
    const wb = line();
    wb.getWorksheet('S')!.getRow(1).splice(2, 1);
    expect(shown(wb)).toBe('A,C*n,link,.,.');
  });

  it('puts the values given in place of the cells it takes', () => {
    const wb = line();
    wb.getWorksheet('S')!.getRow(1).splice(2, 1, 'X', 'Y');
    expect(shown(wb)).toBe('A,X,Y,C*n,link');
  });

  it('says it cannot splice through a merged range', () => {
    const wb = line();
    const ws = wb.getWorksheet('S')!;
    ws.mergeCells('B1:C1');
    // A merged block is one cell wearing several, and the block does not
    // move with the values: ExcelJS lets them slide through it and
    // leaves the block where it was (measured 4.4.0, 2026-11-29).
    expect(() => ws.getRow(1).splice(1, 0, 'X')).toThrow(
      /does not splice a row through the merged range B1:C1/,
    );
    // Nothing moved: the merged block still shows its own value in both
    // its cells, and C's note is where it was.
    expect(shown(wb)).toBe('A,B,Bn,link,.');
  });

  it('puts the row back when a cell of it will not take the value', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (const [i, c] of ['A', 'B', 'C'].entries())
      ws.getCell(`${c}1`).value = i + 1;
    ws.addTable({
      name: 'T',
      ref: 'B3',
      columns: [{ name: 'head' }],
      rows: [[1]],
    });
    ws.getCell('A3').value = 'beside';
    // A table's header cell holds its column's name and nothing else, so
    // the shift is turned down there — after the cells before it have
    // been written. The row goes back as it was.
    expect(() => ws.getRow(3).splice(1, 0, 'X')).toThrow(/table header/);
    expect(ws.getCell('A3').value).toBe('beside');
    expect(ws.getCell('B3').value).toBe('head');
  });

  it('takes an empty value among the ones it is given', () => {
    const wb = line();
    wb.getWorksheet('S')!
      .getRow(1)
      .splice(1, 1, undefined as never, 'Y');
    expect(shown(wb)).toBe('.,Y,B,C*n,link');
  });

  it('counts a cell that holds nothing but a note', () => {
    const wb = line();
    const ws = wb.getWorksheet('S')!;
    ws.getCell('E1').note = 'only a note';
    ws.getRow(1).splice(1, 0, 'X');
    // A note sits beside the cell rather than in it, so a row that
    // counted only the cells holding a value would write over it.
    expect(ws.getCell('D1').value).toBe('C');
    expect(ws.getCell('E1').value).toMatchObject({ text: 'go' });
    expect(ws.getCell('F1').note).toBe('only a note');
    expect(ws.getCell('E1').note).toBeUndefined();
  });

  it('says it cannot splice a row through a link over a range', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'A';
    ws.getCell('E1').value = { text: 'go', hyperlink: 'https://example.com' };
    // A link over a range is one a file holds; nothing here writes one.
    // It covers cells that hold nothing of their own, and the cells of
    // such a link can only be changed as a whole.
    const over = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('ref="E1"', 'ref="E1:F1"'),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(over);
    const sheetBack = back.getWorksheet('S')!;
    expect(() => sheetBack.getRow(1).splice(1, 0, 'X')).toThrow(
      /can only be changed as a whole/,
    );
    // And the row is as it was.
    expect(sheetBack.getCell('A1').value).toBe('A');
    expect(sheetBack.getCell('E1').value).toMatchObject({ text: 'go' });
  });

  it('leaves the notes and links of other rows out of its reach', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'A';
    ws.getCell('E2').value = {
      text: 'other',
      hyperlink: 'https://example.com',
    };
    ws.getCell('G2').note = 'on the row below';
    ws.getRow(1).splice(1, 0, 'X');
    expect(ws.getCell('B1').value).toBe('A');
    expect(ws.getCell('E1').value).toBeNull();
    expect(ws.getCell('E2').value).toMatchObject({ text: 'other' });
    expect(ws.getCell('G2').note).toBe('on the row below');
  });

  it('moves a note with who wrote it and whether it is shown', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('B1').value = 'b';
    // ExcelJS's note shape says the text and nothing of who wrote it or
    // whether it is always shown; a note written again from that would
    // lose both, so the move goes through the core.
    ws.core.cell('A1').note = {
      text: 'from Alice',
      author: 'Alice',
      visible: true,
    };
    ws.core.cell('B1').note = { text: 'from Bob', author: 'Bob' };
    ws.getRow(1).splice(1, 0, 'X');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const sheetBack = back.getWorksheet('S')!;
    expect(sheetBack.core.cell('B1').note).toMatchObject({
      text: 'from Alice',
      author: 'Alice',
      visible: true,
    });
    expect(sheetBack.core.cell('C1').note).toMatchObject({
      text: 'from Bob',
      author: 'Bob',
    });
  });

  it('moves a note that names no author', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = 'plain';
    // A file may name no author for a note; the core reads that as
    // `undefined`, and nothing here makes one up — it is left unsaid,
    // and the core writes its own blank author for a note with none.
    const bare = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/comments1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<authors>.*?<\/authors>/, '<authors/>'),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(bare);
    const sheetBack = back.getWorksheet('S')!;
    expect(sheetBack.core.cell('A1').note?.author).toBeUndefined();
    sheetBack.getRow(1).splice(1, 0, 'X');
    const moved = sheetBack.core.cell('B1').note!;
    expect(moved.text).toBe('plain');
    // The core names no author on a note it is given none for, and
    // writes the blank one a file holds for such a note.
    expect(moved.author).toBe('');
  });

  it('puts a note back as it was when the splice is turned down', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.core.cell('A1').note = {
      text: 'beside',
      author: 'Alice',
      visible: true,
    };
    ws.addTable({
      name: 'T',
      ref: 'B1',
      columns: [{ name: 'head' }],
      rows: [[1]],
    });
    expect(() => ws.getRow(1).splice(1, 0, 'X')).toThrow(/table header/);
    expect(ws.core.cell('A1').note).toMatchObject({
      text: 'beside',
      author: 'Alice',
      visible: true,
    });
  });

  it('leaves the note drawing alone when the splice is turned down', async () => {
    const made = new Workbook();
    const first = made.addWorksheet('S');
    first.getCell('A1').value = 'a';
    first.core.cell('A1').note = { text: 'beside', author: 'Alice' };
    // A note is drawn in a VML shape, which says how big its box is and
    // may carry anything else a writer put there; compat can write a
    // note but not that, so a note it does not have to touch is left
    // alone — here, a note on a row whose splice is turned down.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/drawings/vmlDrawing1.vml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace('width:96pt;height:55.5pt', 'width:144pt;height:72pt'),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    ws.addTable({
      name: 'T',
      ref: 'B1',
      columns: [{ name: 'head' }],
      rows: [[1]],
    });
    expect(() => ws.getRow(1).splice(1, 0, 'X')).toThrow(/table header/);
    const written = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    expect(partOf(written, 'xl/drawings/vmlDrawing1.vml')).toContain(
      'width:144pt;height:72pt',
    );
  });

  it('leaves the cells beside it alone when nothing moves', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A2').value = 2;
    ws.getCell('B1').value = {
      formula: 'SUM(A1:A2)',
      result: 3,
      shareType: 'array',
      ref: 'B1:B2',
    };
    // As many values as cells taken out: only A1 changes, and what is
    // beside it is none of this splice's business.
    ws.getRow(1).splice(1, 1, 'new');
    expect(ws.getCell('A1').value).toBe('new');
    expect(ws.getCell('B1').value).toMatchObject({ formula: 'SUM(A1:A2)' });
  });

  it('says it cannot move an array formula', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = 2;
    ws.getCell('B1').value = {
      formula: 'SUM(A1:A2)',
      result: 3,
      shareType: 'array',
      ref: 'B1:B2',
    };
    // Its `ref` says which cells it fills, and moving the formula along
    // the row does not move that: ExcelJS writes it at the new cell with
    // the old `ref` still on it (measured 4.4.0, 2026-11-29).
    expect(() => ws.getRow(1).splice(1, 0, 'X')).toThrow(
      /does not move the array formula on B1/,
    );
    expect(ws.getCell('A1').value).toBe(1);
  });

  it('refuses what is no splice at all', () => {
    const ws = line().getWorksheet('S')!;
    expect(() => ws.getRow(1).splice(0, 1)).toThrow(/start/);
    expect(() => ws.getRow(1).splice(1, -1)).toThrow(/count/);
    expect(() => ws.getRow(1).splice(16_384, 0, 'a', 'b')).toThrow(
      /a row ends at column 16384/,
    );
  });
});
