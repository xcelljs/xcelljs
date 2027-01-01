/**
 * Notes through the compat surface, against what ExcelJS 4.4.0 gave for
 * the same code (measured 2026-11-27).
 */
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

/** One part out of a written package, by name. */
async function partOf(wb: Workbook, name: string): Promise<string | undefined> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const text = new TextDecoder();
  for (let i = 0; i + 4 <= bytes.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const method = view.getUint16(i + 8, true);
    const compressed = view.getUint32(i + 18, true);
    const nameLength = view.getUint16(i + 26, true);
    const extraLength = view.getUint16(i + 28, true);
    const start = i + 30 + nameLength + extraLength;
    if (text.decode(bytes.subarray(i + 30, i + 30 + nameLength)) !== name)
      continue;
    const data = bytes.subarray(start, start + compressed);
    return text.decode(method === 0 ? data : inflateRawSync(data));
  }
  return undefined;
}

/**
 * The box ExcelJS reads for a note compat wrote without shaping one:
 * Excel's own box, which says nothing about its insets and writes both `WithCells` elements (`absolute`).
 */
const PLAIN_READ = {
  margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
  protection: {},
  editAs: 'absolute',
};

describe('a note on a cell', () => {
  it('goes in as text and comes back as text', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = 'plain note';
    expect(ws.getCell('A1').note).toBe('plain note');
    expect(ws.getCell('B1').note).toBeUndefined();

    const back = await reread(wb);
    expect(back.getWorksheet('S')!.getCell('A1').note).toBe('plain note');
  });

  it('keeps the runs it is written in', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').note = {
      texts: [
        { font: { bold: true, size: 12, name: 'Calibri' }, text: 'bold ' },
        { text: 'rest' },
      ],
    };
    const back = await reread(wb);
    expect(back.getWorksheet('S')!.getCell('A1').note).toEqual({
      ...PLAIN_READ,
      texts: [
        { text: 'bold ', font: { bold: true, size: 12, name: 'Calibri' } },
        { text: 'rest' },
      ],
    });
  });

  it('is written where Excel reads one', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').note = 'see me';
    const comments = await partOf(wb, 'xl/comments1.xml');
    expect(comments).toContain('<comment ref="B2"');
    expect(comments).toContain('see me');
    // The box itself lives in the VML drawing the sheet points at.
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain(
      '<legacyDrawing',
    );
  });

  it('writes its text as a run, where ExcelJS looks for it', async () => {
    // ExcelJS's comment parser reads the text inside `<r>` only, so a
    // note written as `<text><t>…` comes back from it with `texts: []`
    // — its own file, unreadable to it (measured 4.4.0, 2026-11-27).
    // Excel reads both, so compat writes the one both read.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = 'Plain note';
    const comments = await partOf(wb, 'xl/comments1.xml');
    expect(comments).toContain('<r><t>Plain note</t></r>');
    // And it is still plain text on the way back.
    expect((await reread(wb)).getWorksheet('S')!.getCell('A1').note).toBe(
      'Plain note',
    );
  });

  it('takes the empty note ExcelJS leaves behind', async () => {
    // `note = undefined` in ExcelJS writes `<comment><text/></comment>`,
    // which it reads back as `{texts: [], margins, anchor, editAs,
    // protection}` (measured 4.4.0, 2026-11-27). Code moving that note
    // over to compat gets a note with nothing in it, not a refusal.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').note = {
      texts: [],
      margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
      anchor: '1, 6, 0, 14, 3, 2, 4, 16',
      editAs: 'absolute',
      protection: { locked: 'True', lockText: 'True' },
    };
    expect(ws.getCell('A1').note).toBe('');
  });

  it('takes a box key ExcelJS read as nothing at all', () => {
    // ExcelJS reads `protection: {locked: undefined, lockText: undefined}`
    // for a box whose VML says neither — what compat writes (measured
    // 4.4.0, 2026-11-27, reading a file compat had just written).
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').note = {
      texts: [{ text: 'x' }],
      protection: { locked: undefined, lockText: undefined },
    };
    expect(ws.getCell('A1').note).toBe('x');
  });

  it('takes a note that came back through ExcelJS from our own file', () => {
    // compat's note box says nothing about its insets, as Excel's does
    // not, and ExcelJS reads that as `inset: [NaN]` (measured 4.4.0,
    // 2026-11-27). Putting that note on another cell must still work.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').note = {
      texts: [{ font: { bold: true }, text: 'from there' }],
      margins: { insetmode: 'auto', inset: [Number.NaN] },
      editAs: 'absolute',
      protection: { locked: 'True', lockText: 'True' },
    };
    expect(ws.getCell('A1').note).toEqual({
      ...PLAIN_READ,
      texts: [{ text: 'from there', font: { bold: true } }],
    });
  });

  it('is taken out of the file when it is removed', async () => {
    // ExcelJS leaves `<comment ref="A1"><text/></comment>` behind, which
    // reads back as `{ texts: [] }` and opens in Excel as an empty yellow
    // box nobody asked for (measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = 'gone';
    ws.getCell('A1').note = undefined;
    expect(ws.getCell('A1').note).toBeUndefined();
    expect(await partOf(wb, 'xl/comments1.xml')).toBeUndefined();
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      '<legacyDrawing',
    );
  });

  it('stays on a cell holding nothing', async () => {
    // ExcelJS writes this note and then cannot read it back: it only
    // hands notes to cells the sheet already holds, and an empty cell is
    // not one (measured 4.4.0, 2026-11-27 — `C9.note` came back
    // `undefined` from the file ExcelJS had just written).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('C9').note = 'lonely';
    const back = await reread(wb);
    expect(back.getWorksheet('S')!.getCell('C9').note).toBe('lonely');
  });

  it('is copied from one cell to another as it is read', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = {
      texts: [{ font: { italic: true }, text: 'mine' }],
    };
    const once = await reread(wb);
    const read = once.getWorksheet('S')!;
    read.getCell('B1').note = read.getCell('A1').note;
    expect((await reread(once)).getWorksheet('S')!.getCell('B1').note).toEqual({
      ...PLAIN_READ,
      texts: [{ text: 'mine', font: { italic: true } }],
    });
  });

  it('takes a note that came through ExcelJS itself', () => {
    // Word for word what ExcelJS 4.4.0 reads back for a note it wrote
    // (measured 2026-11-27). Code carrying one of those over — out of a
    // workbook ExcelJS read, or written with ExcelJS's defaults spelled
    // out — asks for nothing compat would not have done anyway.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').note = {
      texts: [{ font: { italic: true }, text: 'one run font' }],
      margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
      anchor: '1, 6, 0, 14, 3, 2, 4, 16',
      editAs: 'absolute',
      protection: { locked: 'True', lockText: 'True' },
    };
    expect(ws.getCell('A1').note).toEqual({
      ...PLAIN_READ,
      texts: [{ text: 'one run font', font: { italic: true } }],
    });
  });

  it('gives a copy, not the note the sheet holds', () => {
    // ExcelJS hands back what it holds, so `note.margins = {…}` — the
    // README's own "Cell Comments Margins" snippet — reaches the file
    // there (measured 4.4.0, 2026-11-27). Compat cannot carry the box,
    // and a change that did nothing in silence would be worse.
    const ws = new Workbook().addWorksheet('S');
    ws.getCell('A1').note = { texts: [{ font: { bold: true }, text: 'x' }] };
    const read = ws.getCell('A1').note as { margins?: unknown };
    expect(() => {
      read.margins = { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] };
    }).toThrow(TypeError);
  });

  it('keeps the author the file names', async () => {
    // ExcelJS writes `Author` over every note it saves; compat leaves the
    // author alone, here through a note the core put an author on.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.core.cell('A1').note = { text: 'first', author: '홍길동' };
    const read = (await reread(wb)).getWorksheet('S')!;
    expect(read.core.cell('A1').note?.author).toBe('홍길동');
    read.getCell('A1').note = 'second';
    expect(read.core.cell('A1').note).toMatchObject({
      text: 'second',
      author: '홍길동',
    });
  });

  it('draws the box it is asked for, and refuses one it cannot', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    // A run with a font of its own: ExcelJS turns a note of one plain
    // run back into a string, box and all, and so does compat.
    ws.getCell('A1').note = {
      texts: [{ text: 'x', font: { bold: true } }],
      editAs: 'twoCells',
      protection: { locked: 'False', lockText: 'False' },
      margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
    };
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').note).toEqual({
      texts: [{ text: 'x', font: { bold: true } }],
      editAs: 'twoCells',
      protection: { locked: 'False', lockText: 'False' },
      margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
    });
    expect(() => {
      ws.getCell('B1').note = {
        texts: [{ text: 'x' }],
        editAs: 'sideways' as never,
      };
    }).toThrow(/`editAs` is 'twoCells', 'oneCells', 'absolute'/);
    // Nothing was written on the way to the refusal.
    expect(ws.getCell('B1').note).toBeUndefined();
  });

  it('takes back the box it hands over, insets and all', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // A box with an inset mode but no insets of its own, which is what
    // ExcelJS reads as `[NaN]`.
    ws.getCell('A1').note = {
      texts: [{ text: 'x', font: { bold: true } }],
      margins: { insetmode: 'custom' },
    };
    const read = ws.getCell('A1').note as { margins: { inset: number[] } };
    expect(read.margins.inset).toEqual([Number.NaN]);
    // Put straight back on its own cell, and copied onto another.
    ws.getCell('A1').note = read as never;
    ws.getCell('A3').note = read as never;
    const back = (await reread(wb)).getWorksheet('S')!;
    for (const ref of ['A1', 'A3'])
      expect(back.getCell(ref).note).toEqual({
        texts: [{ text: 'x', font: { bold: true } }],
        margins: { insetmode: 'custom', inset: [Number.NaN] },
        protection: {},
        editAs: 'absolute',
      });
    const vml = (await partOf(wb, 'xl/drawings/vmlDrawing1.vml'))!;
    expect(vml.match(/o:insetmode="custom"/g)).toHaveLength(2);
    expect(vml).not.toContain('inset="');
  });

  it('says ExcelJS’s own spacing where Excel spaces the box', async () => {
    // ExcelJS 4.4.0 gives these back from its own file (2027-01-02). They
    // are left out of the file here, since they mean Excel's own.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const margins = {
      insetmode: 'auto' as const,
      inset: [0.13, 0.13, 0.25, 0.25],
    };
    const texts = [{ text: 'x', font: { bold: true } }];
    ws.getCell('A1').value = 1;
    ws.getCell('A1').note = { texts, margins };
    const back = (await reread(wb)).getWorksheet('S')!;
    for (const sheet of [ws, back])
      expect(sheet.getCell('A1').note).toMatchObject({ margins });
    expect(await partOf(wb, 'xl/drawings/vmlDrawing1.vml')).not.toContain(
      'inset="',
    );
  });

  it('takes its box along when a splice pushes it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').note = {
      texts: [{ text: 'boxed', font: { bold: true } }],
      editAs: 'twoCells',
      protection: { locked: 'False', lockText: 'False' },
    };
    // `row.splice` writes the note on its new cell rather than moving
    // the shape, so the box has to go with it.
    ws.getRow(1).splice(1, 0, 'X');
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('B1').note).toEqual({
      texts: [{ text: 'boxed', font: { bold: true } }],
      editAs: 'twoCells',
      protection: { locked: 'False', lockText: 'False' },
      margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
    });
  });

  it('moves with the cell a splice pushes', async () => {
    // ExcelJS's `spliceRows` loses the note of every row it moves: after
    // inserting one row the notes of rows 2-4 were gone, from memory and
    // from the file it then wrote. Its `spliceColumns` carries them
    // (measured 4.4.0, 2026-11-27). compat carries both.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (const r of [1, 2]) {
      ws.getCell(`A${r}`).value = `a${r}`;
      ws.getCell(`A${r}`).note = `n${r}`;
    }
    ws.getCell('C1').value = 'c1';
    ws.getCell('C1').note = 'far';
    ws.spliceRows(2, 0, []);
    ws.spliceColumns(2, 0, []);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.getCell('A1').note).toBe('n1');
    expect(back.getCell('A3').note).toBe('n2');
    expect(back.getCell('D1').note).toBe('far');
  });

  it('stays on a cell a splice writes over', async () => {
    // ExcelJS drops it: after `spliceRows(2, 1, ['rep'])` the replaced
    // row's note was gone while its neighbours kept theirs, and the same
    // for a replaced column (measured 4.4.0, 2026-11-27). Excel keeps a
    // note when you type over the cell, and so does compat.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'a2';
    ws.getCell('A2').note = 'stays';
    ws.spliceRows(2, 1, ['rep']);
    expect(ws.getCell('A2').value).toBe('rep');
    const back = await reread(wb);
    expect(back.getWorksheet('S')!.getCell('A2').note).toBe('stays');
  });
});
