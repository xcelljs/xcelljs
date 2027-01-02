/**
 * The streaming writer against what ExcelJS 4.4.0 does with the same code
 * (measured 2026-11-30).
 */
import type { ConditionalFormattingLike } from './conditional-format';
import type { WritableLike } from './outlet';

import { describe, expect, it, vi } from 'vitest';

import { Workbook } from './index';
import { stream } from './stream';
import { streamedPartOf } from './testing/package';

/** A stream that keeps what it is given, as a test can read it back. */
function sink(): WritableLike & { bytes(): Uint8Array } {
  const chunks: Uint8Array[] = [];
  return {
    write(chunk) {
      chunks.push(chunk);
      return true;
    },
    end() {},
    bytes() {
      const out = new Uint8Array(
        chunks.reduce((all, one) => all + one.length, 0),
      );
      let at = 0;
      for (const one of chunks) {
        out.set(one, at);
        at += one.length;
      }
      return out;
    },
  };
}

/** The sheet part of a written workbook. */
function sheetOf(bytes: Uint8Array, at = 1): string {
  return streamedPartOf(bytes, `xl/worksheets/sheet${at}.xml`)!;
}

describe('a streamed workbook', () => {
  it('gives each shared formula an index of its own as rows go out', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = { formula: 'A1*2', result: 2 };
    ws.getCell('B2').value = { sharedFormula: 'B1', result: 4 };
    ws.getRow(1).commit();
    ws.getRow(2).commit();
    // The first group's cells are out of the buffer by now; its index is
    // in the file all the same, so the next group must not take it.
    ws.getCell('C5').value = { formula: 'A5*3', result: 3 };
    ws.getCell('C6').value = { sharedFormula: 'C5', result: 6 };
    ws.getRow(5).commit();
    ws.getRow(6).commit();
    await ws.commit();
    await wb.commit();
    expect(sheetOf(out.bytes())).toContain('<f t="shared" ref="C5:C6" si="1">');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getCell('B2').formula).toBe('A2*2');
    expect(read.getCell('C6').formula).toBe('A6*3');
  });

  it('writes a shared formula, and says so when its cell is gone', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = 2;
    ws.getCell('B1').value = { formula: 'A1*2', result: 2 };
    ws.getCell('B2').value = { sharedFormula: 'B1', result: 4 };
    ws.getRow(1).commit();
    ws.getRow(2).commit();
    await ws.commit();
    await wb.commit();
    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('<f t="shared" ref="B1:B2" si="0">A1*2</f>');
    expect(sheet).toContain('<c r="B2"><f t="shared" si="0"/><v>4</v></c>');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getCell('B2').value).toEqual({
      sharedFormula: 'B1',
      result: 4,
    });
    expect(read.getCell('B2').formula).toBe('A2*2');

    // A cell can only share with one the writer still holds: the row it
    // is in is already in the file, `ref` and all.
    const second = sink();
    const other = new stream.xlsx.WorkbookWriter({ stream: second });
    const sheet2 = other.addWorksheet('S');
    sheet2.getCell('B1').value = { formula: 'A1*2' };
    sheet2.getRow(1).commit();
    expect(() => {
      sheet2.getCell('B2').value = { sharedFormula: 'B1' };
    }).toThrow(/row 1 of "S" is not here any more/);
  });

  it('writes a gradient fill, which reads back as a file’s does', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['a', 'b']);
    row.getCell(1).fill = {
      type: 'gradient',
      gradient: 'angle',
      degree: 90,
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    };
    row.getCell(2).fill = {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [{ position: 0, color: { theme: 4 } }],
    };
    row.commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getCell('A1').fill).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 90,
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    });
    expect(read.getCell('B1').fill).toEqual({
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [{ position: 0, color: { theme: 4 } }],
    });
  });

  it('writes the rows as they are committed, and keeps none of them', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.columns = [
      { header: 'Id', key: 'id', width: 10 },
      { header: 'Name', key: 'name' },
    ];
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    ws.addRow({ id: 1, name: 'a' }).commit();
    // A row that is written out is let go of, as in ExcelJS: what it held
    // is in the file, and the sheet no longer has it.
    expect(() => ws.getRow(1)).toThrow(/not here any more/);
    expect(() => ws.getCell('A2')).toThrow(/not here any more/);
    // Cells can still be merged across rows that have not gone yet.
    ws.mergeCells('A3:B4');
    ws.getCell('A3').value = 'merged';
    ws.getRow(4).commit();
    ws.addRow({ id: 5, name: 'e' }).commit();
    ws.commit();
    await wb.commit();

    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('<pane ySplit="1"');
    expect(sheet).toContain(
      '<col min="1" max="1" width="10" customWidth="1"/>',
    );
    expect(sheet).toContain('<mergeCell ref="A3:B4"/>');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getRow(1).values).toEqual([undefined, 'Id', 'Name']);
    expect(read.getRow(2).values).toEqual([undefined, 1, 'a']);
    expect(read.getCell('A3').value).toBe('merged');
    expect(read.getRow(5).values).toEqual([undefined, 5, 'e']);
  });

  it('writes the names its cells were given, as ExcelJS streams them', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('Data');
    const row = ws.addRow([1, 2]);
    row.getCell(1).name = 'StreamLabel';
    row.getCell(2).names = ['two', 'three'];
    expect(row.getCell(1).names).toEqual(['StreamLabel']);
    wb.definedNames.add('Data!$D$4', 'later');
    row.commit();
    ws.commit();
    await wb.commit();
    // Byte for byte what ExcelJS 4.4.0 wrote for the same code, but for
    // `later`, which it has no streaming `definedNames` for.
    expect(streamedPartOf(out.bytes(), 'xl/workbook.xml')).toContain(
      '<definedNames><definedName name="StreamLabel">Data!$A$1</definedName>' +
        '<definedName name="two">Data!$B$1</definedName>' +
        '<definedName name="three">Data!$B$1</definedName>' +
        '<definedName name="later">Data!$D$4</definedName></definedNames>',
    );
  });

  it('carries what a cell holds beside its value', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['bold', 'linked', 'noted']);
    row.getCell(1).font = { bold: true };
    row.getCell(2).value = { text: 'site', hyperlink: 'https://example.com/' };
    row.getCell(3).note = 'a note';
    row.height = 30;
    row.commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getCell('A1').font).toMatchObject({ bold: true });
    expect(read.getCell('B1').value).toMatchObject({
      hyperlink: 'https://example.com/',
    });
    expect(read.getCell('C1').note).toBe('a note');
    expect(read.getRow(1).height).toBe(30);
  });

  it('writes everything at the workbook’s commit, as ExcelJS does', async () => {
    // "it is possible to build the entire workbook without committing any
    // rows" — the README. Nothing is lost by it, only the memory.
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1, 2]);
    ws.addRow([3, 4]);
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getSheetValues()).toEqual([
      undefined,
      [undefined, 1, 2],
      [undefined, 3, 4],
    ]);
  });

  it('writes its sheets in the order they were added', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    // ExcelJS writes a sheet's rows into a part of its own as they come;
    // the core writes one part at a time, so the rows of a sheet whose
    // turn it is not wait where they are (apps/docs/migration.md).
    b.addRow(['b1']).commit();
    a.addRow(['a1']).commit();
    b.addRow(['b2']).commit();
    // The later sheet is told it is done first; it still goes second,
    // and the first one keeps the writer until it is told as well.
    b.commit();
    await new Promise((go) => setTimeout(go, 1));
    expect(b.committed).toBe(false);
    a.commit();
    await wb.commit();
    expect(sheetOf(out.bytes(), 1)).toContain('a1');
    expect(sheetOf(out.bytes(), 2)).toContain('b2');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.worksheets.map((sheet) => sheet.name)).toEqual(['A', 'B']);
  });

  it('keeps the bytes where it was given no stream', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ useSharedStrings: true });
    expect(wb.stream!.read()).toBeNull();
    const ws = wb.addWorksheet('S');
    ws.addRow(['shared', 'shared']).commit();
    ws.commit();
    await wb.commit();
    const bytes = wb.stream!.read()!;
    // What was read is used up, as ExcelJS's buffer reads.
    expect(wb.stream!.read()).toBeNull();
    expect(streamedPartOf(bytes, 'xl/sharedStrings.xml')).toContain('>shared<');
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.getWorksheet('S')!.getCell('B1').value).toBe('shared');
  });

  it('hides a sheet, until its first row has gone', async () => {
    const wb = new stream.xlsx.WorkbookWriter({});
    const lists = wb.addWorksheet('Lists', { state: 'veryHidden' });
    lists.addRow([1]).commit();
    expect(() => (lists.state = 'visible')).toThrow(/before its rows/);
    lists.commit();
    const ws = wb.addWorksheet('S');
    ws.state = 'hidden';
    expect(ws.state).toBe('hidden');
    wb.addWorksheet('Data');
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(wb.stream!.read()!);
    expect(back.worksheets.map((sheet) => sheet.state)).toEqual([
      'veryHidden',
      'hidden',
      'visible',
    ]);
  });

  it('says what cannot be said once a row has gone', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    // The core writes these ahead of the rows, and ExcelJS drops them
    // there without a word (4.4.0 measured).
    expect(() => (ws.views = [{ state: 'frozen', ySplit: 1 }])).toThrow(
      /before its rows/,
    );
    expect(() => (ws.columns = [{ header: 'h' }])).toThrow(/before its rows/);
    // What is written after the rows is still open until the commit.
    ws.autoFilter = 'A1:A1';
    ws.pageSetup.orientation = 'landscape';
    ws.commit();
    expect(() => ws.addRow([2])).toThrow(/already committed/);
    await wb.commit();
    await expect(wb.commit()).rejects.toThrow(/already committed/);
    expect(() => wb.addWorksheet('T')).toThrow(/already committed/);
  });

  it('finds a row it still holds, and none it has written out', () => {
    // ExcelJS 4.4.0's streaming `findRow` counts from the first row the
    // sheet still holds, so a committed row lands below the start of its
    // array and comes back as nothing rather than as an error (read in
    // `worksheet-writer.js`, 2026-12-06).
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    const kept = ws.addRow([2]);
    expect(ws.findRow(kept.number)?.number).toBe(kept.number);
    expect(ws.findRow(1)).toBeUndefined();
    expect(ws.findCell('A1')).toBeUndefined();
    expect(ws.findCell('A2')?.value).toBe(2);
  });

  it('says what the sheet says, as the document one does', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    expect(ws.committed).toBe(false);
    ws.columns = [
      { header: 'Id', key: 'id', width: 10 },
      { header: 'Name', key: 'name' },
    ];
    expect(ws.columns.map((column) => column.width)).toEqual([10, 9]);
    expect(ws.getColumn(1).width).toBe(10);
    expect(ws.getColumnKey('id')!.number).toBe(1);
    // `setColumnKey(key, column)`, the way ExcelJS takes it.
    ws.setColumnKey('who', ws.getColumn(2));
    expect(ws.getColumnKey('who')!.number).toBe(2);
    const keyed: [string, number][] = [];
    ws.eachColumnKey((column, key) => keyed.push([key, column.number]));
    expect(keyed).toEqual([
      ['id', 1],
      ['who', 2],
    ]);
    ws.deleteColumnKey('id');
    expect(ws.getColumnKey('id')).toBeUndefined();
    ws.setColumnKey('id', ws.getColumn(1));
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    expect(ws.views[0]!.state).toBe('frozen');
    ws.headerFooter.oddHeader = '&CTitle';
    ws.pageSetup.orientation = 'landscape';
    ws.addRow({ id: 1, who: 'a' }).commit();
    // Every row has gone out, so there is no last one, as ExcelJS has it.
    expect(ws.lastRow).toBeUndefined();
    ws.addRow({ id: 2, who: 'b' });
    expect(ws.lastRow!.number).toBe(3);
    const seen: number[] = [];
    ws.eachRow((_row, number) => seen.push(number));
    expect(seen).toEqual([3]);
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          style: { font: { bold: true } },
        },
      ],
    });
    ws.autoFilter = 'A1:B1';
    expect(ws.autoFilter).toBe('A1:B1');
    await ws.protect('secret', { selectLockedCells: false, spinCount: 10 });
    ws.unprotect();
    await ws.protect();
    await ws.protect(undefined, { formatCells: true });
    expect(() => ws.removeConditionalFormatting(0)).toThrow(/does not support/);
    ws.commit();
    expect(ws.committed).toBe(false);
    await wb.commit();
    expect(ws.committed).toBe(true);

    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('<sheetProtection');
    expect(sheet).toContain('<conditionalFormatting sqref="A1:A3">');
    expect(sheet).toContain('orientation="landscape"');
    expect(sheet).toContain('&amp;CTitle');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getRow(3).values).toEqual([
      undefined,
      2,
      'b',
    ]);
  });

  it('takes the rules back, and writes a row that says nothing', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addConditionalFormatting({
      ref: 'A1',
      rules: [
        {
          type: 'expression',
          formulae: ['TRUE'],
          style: { font: { bold: true } },
        },
      ],
    });
    ws.removeConditionalFormatting();
    // A row with nothing in it and nothing of its own is not written.
    ws.getRow(1).commit();
    ws.addRow(['a']).commit();
    ws.commit();
    await wb.commit();
    expect(sheetOf(out.bytes())).not.toContain('<conditionalFormatting');
    expect(sheetOf(out.bytes())).toContain('<row r="2"');
  });

  it('waits for a stream that says it is full', async () => {
    const chunks: Uint8Array[] = [];
    const waiting: (() => void)[] = [];
    const full: WritableLike = {
      write(chunk) {
        chunks.push(chunk);
        return false;
      },
      end(done) {
        done?.();
      },
      once(event, handler) {
        if (event === 'drain') waiting.push(() => handler());
        return undefined;
      },
    };
    const wb = new stream.xlsx.WorkbookWriter({ stream: full });
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 500; row++) ws.addRow([row, 'text']).commit();
    ws.commit();
    const done = wb.commit();
    // Nothing goes out until the stream asks for more.
    const drain = setInterval(() => waiting.shift()?.(), 0);
    await done;
    clearInterval(drain);
    expect(chunks.length).toBeGreaterThan(1);
  });

  it('carries what a column and a note hold', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.columns = [
      {
        key: 'a',
        hidden: true,
        outlineLevel: 1,
        style: { font: { bold: true } },
      },
      { key: 'b', width: 12 },
    ];
    // A column with nothing but a width of the sheet's own.
    ws.getColumn(4).hidden = true;
    const row = ws.addRow({ a: 1, b: 2 });
    row.getCell(2).note = {
      texts: [{ text: 'said', font: { bold: true } }],
    };
    row.getCell(2).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    };
    row.commit();
    // A row with a height of its own and nothing in it is still a row.
    ws.getRow(5).height = 40;
    ws.getRow(5).commit();
    ws.commit();
    await wb.commit();
    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('hidden="1"');
    expect(sheet).toContain('outlineLevel="1"');
    expect(sheet).toContain('<row r="5" ht="40"');
    expect(sheet).toContain('<dataValidation');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getCell('B1').note).toMatchObject({
      texts: [{ text: 'said' }],
    });
  });

  it('writes nothing of a workbook with no sheet, and says so', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    await expect(wb.commit()).rejects.toThrow(/at least one sheet/);
  });

  it('writes a sheet given rows after the one before it closed', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    a.addRow(['a1']).commit();
    a.commit();
    // The first sheet is closed before the second says anything.
    while (!a.committed) await new Promise((go) => setTimeout(go, 1));
    b.addRow(['b1']).commit();
    b.commit();
    await wb.commit();
    expect(sheetOf(out.bytes(), 2)).toContain('b1');
  });

  it('takes a stream that says it is full and asks for nothing', async () => {
    const chunks: Uint8Array[] = [];
    const wb = new stream.xlsx.WorkbookWriter({
      stream: {
        write(chunk) {
          chunks.push(chunk);
          return false;
        },
        end() {},
      },
    });
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 200; row++) ws.addRow([row]).commit();
    ws.commit();
    await wb.commit();
    expect(chunks.length).toBeGreaterThan(0);
  });

  it('carries what a row and a cell say of themselves', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['a', 'b']);
    row.hidden = true;
    row.font = { italic: true };
    // A cell emptied after it was written is still a cell of the row, and
    // says nothing.
    row.getCell(2).value = null;
    row.getCell(3).note = {
      texts: [{ text: 'said' }],
      // ExcelJS's own shape for a note that is always shown.
    };
    row.commit();
    ws.commit();
    await wb.commit();
    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('hidden="1"');
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getRow(1).font).toMatchObject({
      italic: true,
    });
  });

  it('takes a note and a cell the core itself was given', async () => {
    // Notes written through compat always carry their runs and never an
    // author; a file read into the buffer can say both, and the sheet
    // writer carries what it is given either way.
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['a', 'b']);
    ws.buffer.core.cell(1, 2).note = {
      text: 'plain',
      author: 'Someone',
      visible: true,
    };
    // A cell emptied before it is written is still a cell, and a cell the
    // core was given itself has no format of its own.
    row.getCell(3).value = 'gone';
    row.getCell(3).value = null;
    ws.buffer.core.cell(1, 5).value = 'core';
    row.commit();
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    // One run with no font of its own is a plain string, as ExcelJS reads it.
    expect(read.getCell('B1').note).toBe('plain');
    expect(read.getCell('C1').value).toBeNull();
  });

  it('fits to pages, which is written before the rows', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    // The README's Page Setup example; the file says this one in
    // `<sheetPr>`, ahead of the rows.
    ws.pageSetup.fitToPage = true;
    ws.pageSetup.fitToWidth = 1;
    ws.addRow([1]).commit();
    // The rest of the page setup is still open until the commit.
    ws.pageSetup.orientation = 'landscape';
    ws.commit();
    await wb.commit();
    const sheet = sheetOf(out.bytes());
    expect(sheet).toContain('<pageSetUpPr fitToPage="1"/>');
    expect(sheet).toContain('fitToWidth="1"');
    expect(sheet).toContain('orientation="landscape"');
  });

  it('carries the copies, resolution and printer flag out', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    // All of these are written after the rows, so they are what the
    // sheet says at its commit.
    ws.pageSetup.copies = 4;
    ws.pageSetup.horizontalDpi = 300;
    ws.pageSetup.verticalDpi = 600;
    ws.pageSetup.usePrinterDefaults = false;
    ws.pageSetup.useFirstPageNumber = true;
    ws.commit();
    await wb.commit();
    expect(sheetOf(out.bytes())).toContain(
      '<pageSetup firstPageNumber="1" useFirstPageNumber="1" copies="4" ' +
        'horizontalDpi="300" verticalDpi="600" usePrinterDefaults="0"/>',
    );
  });

  it('says the page setup cannot change once the sheet is committed', () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    ws.pageSetup.copies = 2;
    ws.addRow([1]).commit();
    // Still open: the rest of the page setup is written after the rows.
    ws.pageSetup.copies = 3;
    ws.commit();
    // Closed: what it says now would be taken and dropped, or worse,
    // slip into a file the caller thinks is already written.
    const settled = /sheet "S" is already committed, so its page setup/;
    expect(() => {
      ws.pageSetup.copies = 5;
    }).toThrow(settled);
    expect(() => {
      ws.pageSetup.margins.left = 0.1;
    }).toThrow(settled);
    // Reading it is still fine, as it is in ExcelJS.
    expect(ws.pageSetup.copies).toBe(3);
  });

  it('says fitting to pages cannot change once a row has gone', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.pageSetup.fitToPage = true;
    await expect(wb.commit()).rejects.toThrow(/`pageSetup.fitToPage`/);
  });

  it('refuses a row kept past its commit, and waits where asked', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['a']);
    // Awaiting the commit waits for the output to take the row, which is
    // what holds a producer that never lets go to the row it is on.
    await row.commit();
    // The handle is still there, and the row it names is not.
    expect(() => {
      row.getCell(1).value = 'late';
    }).toThrow(/not here any more/);
    expect(() => (row.height = 20)).toThrow(/not here any more/);
    expect(() => ws.getCell('A1')).toThrow(/not here any more/);
    ws.addRow(['b']).commit();
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getSheetValues()).toEqual([
      undefined,
      [undefined, 'a'],
      [undefined, 'b'],
    ]);
  });

  it('refuses every way of writing to a row that has gone', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow(['a', 'b']);
    const cell = row.getCell(1);
    await row.commit();
    // Handles taken before the commit still point at the row; writing
    // through one would change a buffer nobody reads again.
    const writes: [string, () => void][] = [
      ['value', () => (cell.value = 'late')],
      ['font', () => (cell.font = { bold: true })],
      ['fill', () => (cell.fill = { type: 'pattern', pattern: 'solid' })],
      ['border', () => (cell.border = { top: { style: 'thin' } })],
      ['alignment', () => (cell.alignment = { horizontal: 'center' })],
      ['numFmt', () => (cell.numFmt = '0.00')],
      ['protection', () => (cell.protection = { locked: false })],
      ['style', () => (cell.style = { font: { bold: true } })],
      ['note', () => (cell.note = 'late')],
      [
        'dataValidation',
        () =>
          (cell.dataValidation = {
            type: 'list',
            allowBlank: true,
            formulae: ['"a,b"'],
          }),
      ],
      ['row values', () => (row.values = ['x'])],
      ['row height', () => (row.height = 20)],
      ['row hidden', () => (row.hidden = true)],
      ['row outline', () => (row.outlineLevel = 1)],
      ['row font', () => (row.font = { bold: true })],
      ['row style', () => (row.style = { font: { bold: true } })],
      ['row splice', () => row.splice(1, 1, 'z')],
      ['row getCell', () => (row.getCell(1).value = 'late')],
      ['merge over it', () => ws.mergeCells('A1:B2')],
      // The box around the two cells starts on the row that has gone,
      // and the block a merge would make there is refused before the
      // one the master holds is taken apart.
      ['merge into it', () => ws.getCell('A2').merge(cell)],
    ];
    for (const [what, write] of writes) {
      const says = (): string => {
        try {
          write();
        } catch (error) {
          return (error as Error).message;
        }
        return 'written, and lost';
      };
      expect([what, says()]).toEqual([
        what,
        expect.stringContaining('not here any more'),
      ]);
    }
    ws.commit();
    await wb.commit();
  });

  it('leaves a written-out block alone when it cannot grow', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.mergeCells('A1:B1');
    // Handles taken while the row is still here, as a caller would hold
    // them: the row goes out from under them.
    const master = ws.getCell('A1');
    const taken = ws.getCell('C1');
    await ws.getRow(1).commit();
    // The block is in the file already, so growing it would have to
    // write over a row nobody reads again: the call is turned down
    // before the block the master holds is taken apart.
    expect(() => taken.merge(master)).toThrow(/not here any more/);
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.core.merges).toEqual(['A1:B1']);
  });

  it('takes no merge once the commit has begun', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'tl';
    ws.getCell('B1').value = 'b';
    const master = ws.getCell('A1');
    const taken = ws.getCell('B1');
    // `wb.commit()` seals every sheet before it writes any of them, so
    // a merge handed over without waiting for it would land in the file
    // or not depending on how far the writing had got.
    const committing = wb.commit();
    expect(() => taken.merge(master)).toThrow(
      /sheet "S" is already committed, so merging/,
    );
    expect(() => ws.mergeCells('A1:B1')).toThrow(
      /sheet "S" is already committed, so merging/,
    );
    await committing;
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const sheet = back.getWorksheet('S')!;
    expect([sheet.core.merges, sheet.getCell('B1').value]).toEqual([[], 'b']);
  });

  it('takes no name once the commit has begun', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('Data');
    ws.getCell('B2').value = 1;
    ws.commit();
    wb.definedNames.add('Data!$B$2', 'N');
    // The names go out with the last part, which the commit writes
    // after every sheet: one given in between would land in the file
    // although the caller has been told the workbook is closing.
    const committing = wb.commit();
    expect(() => wb.definedNames.spliceRows('Data', 1, 0, 1)).toThrow(
      /already committed, so a name/,
    );
    expect(() => wb.definedNames.add('Data!$C$3', 'Late')).toThrow(
      /already committed, so a name/,
    );
    // The model setter takes names out without going through the write
    // path, so it asks before the first of them goes: an empty model
    // was quietly emptying the file.
    expect(() => {
      wb.definedNames.model = [];
    }).toThrow(/already committed, so a name/);
    await committing;
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.definedNames.model).toEqual([
      { name: 'N', ranges: ['Data!$B$2'] },
    ]);
  });

  it('groups the rows of a streamed sheet', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow(['a']).commit();
    ws.addRow(['b']).outlineLevel = 1;
    // A row with no cell is written for its level alone.
    ws.getRow(3).outlineLevel = 2;
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const sheet = back.getWorksheet('S')!;
    expect([1, 2, 3].map((row) => sheet.getRow(row).outlineLevel)).toEqual([
      0, 1, 2,
    ]);
  });

  it('stops where the stream it is writing to fails', async () => {
    // A stream that says `error` while the writer is waiting for it to
    // take more, as Node's do.
    const listeners: Record<string, ((error?: unknown) => void)[]> = {
      drain: [],
      error: [],
    };
    const hears = (event: string, handler: (error?: unknown) => void) => {
      listeners[event]?.push(handler);
      return undefined;
    };
    const wb = new stream.xlsx.WorkbookWriter({
      stream: {
        write: () => false,
        end: (done) => done?.(),
        on: hears,
        once: hears,
      },
    });
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 3000; row++)
      ws.addRow([row, `row ${row} of the sheet`]).commit();
    ws.commit();
    const done = wb.commit();
    const fail = setInterval(() => {
      for (const handler of listeners['error'] ?? [])
        handler(new Error('the pipe broke'));
    }, 0);
    await expect(done).rejects.toThrow(/the pipe broke/);
    clearInterval(fail);
    // The rows that were still waiting for the output are let go of too.
    for (let turn = 0; turn < 5; turn++)
      await new Promise((go) => setTimeout(go, 1));
  });

  it('carries what a cell with nothing in it still holds', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow([]);
    // A note, a link and a rule are the sheet's, not the row's: a cell
    // holding only one of them is not a cell of the row at all.
    row.getCell(1).note = 'noted';
    row.getCell(2).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    };
    ws.buffer.core.cell(1, 3).hyperlink = 'https://example.com/';
    row.getCell(4).value = 'value';
    // A note and a link of a row still to come stay where they are.
    ws.getRow(2).getCell(1).note = 'later';
    ws.buffer.core.cell(2, 2).hyperlink = 'https://example.com/later';
    row.commit();
    ws.getRow(2).commit();
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(read.getCell('A1').note).toBe('noted');
    expect(read.getCell('B1').dataValidation).toMatchObject({ type: 'list' });
    expect(read.getCell('C1').value).toMatchObject({
      hyperlink: 'https://example.com/',
    });
    expect(read.getCell('D1').value).toBe('value');
    expect(read.getCell('A2').note).toBe('later');
  });

  it('lets go of everything a written row held', async () => {
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    for (let number = 1; number <= 50; number++) {
      const row = ws.addRow([number]);
      row.height = 20;
      row.getCell(2).note = `note ${number}`;
      await row.commit();
    }
    // Nothing of those rows is left: not their cells, not their notes,
    // and not the records their heights would keep alive.
    expect(ws.buffer.core.rowNumbers()).toEqual([]);
    expect(ws.buffer.core.notes).toEqual([]);
    ws.commit();
    await wb.commit();
  });

  it('says a column cannot be changed once a row has gone', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.columns = [{ header: 'A', key: 'a', width: 15 }];
    const column = ws.getColumn(1);
    ws.addRow({ a: 1 }).commit();
    // ExcelJS takes the change and writes the old width (4.4.0 measured).
    expect(() => (column.width = 30)).toThrow(/columns are written before/);
    expect(() => (column.hidden = true)).toThrow(/columns are written before/);
    expect(() => (column.font = { bold: true })).toThrow(
      /columns are written before/,
    );
    // Reading one is still reading, as it is there.
    expect(column.width).toBe(15);
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getColumn(1).width).toBe(15);
  });

  it('holds a row of a sheet whose turn has not come, and keeps it', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    a.addRow(['a1']).commit();
    const row = b.addRow(['b1']);
    b.addRow(['b2']);
    // The sheet's turn has not come, so the row is still here — and it
    // is committed all the same, so it is no longer the caller's.
    await row.commit();
    expect(() => {
      row.getCell(1).value = 'changed after the commit';
    }).toThrow(/not here any more/);
    // Walking the sheet walks what it still holds, as ExcelJS walks the
    // rows that are not committed (4.4.0 measured).
    const walked: number[] = [];
    b.eachRow((held, number) => walked.push(number));
    expect(walked).toEqual([2]);
    a.commit();
    b.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('B')!.getCell('A1').value).toBe('b1');
  });

  it('takes what a stream says of a failure, whatever it says', async () => {
    const listeners: ((error?: unknown) => void)[] = [];
    const wb = new stream.xlsx.WorkbookWriter({
      stream: {
        write: () => true,
        end: (done) => done?.(),
        on: (event, handler) =>
          void (event === 'error' && listeners.push(handler)),
      },
    });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    // A stream that says it failed without saying what, and one that
    // says something that is not an error at all.
    for (const handler of listeners) handler();
    ws.commit();
    await expect(wb.commit()).rejects.toThrow(/the stream being written to/);
    const other = new stream.xlsx.WorkbookWriter({
      stream: {
        write: () => true,
        end: (done) => done?.(),
        on: (event, handler) =>
          void (event === 'error' && listeners.push(handler)),
      },
    });
    const sheet = other.addWorksheet('S');
    sheet.addRow([1]).commit();
    for (const handler of listeners.slice(1)) handler('it just stopped');
    sheet.commit();
    await expect(other.commit()).rejects.toThrow(/it just stopped/);
  });

  it('takes what the end of a stream hands back', async () => {
    // Node hands the callback of `end` what went wrong in the finishing,
    // and `null` where nothing did.
    const failing = new stream.xlsx.WorkbookWriter({
      stream: {
        write: () => true,
        end: (done) => done?.(new Error('could not finish')),
      },
    });
    const sheet = failing.addWorksheet('S');
    sheet.addRow([1]).commit();
    sheet.commit();
    await expect(failing.commit()).rejects.toThrow(/could not finish/);

    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({
      stream: {
        write: (chunk) => out.write(chunk),
        end: (done) => done?.(null as never),
      },
    });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.getCell('A1').value).toBe(1);
  });

  it('says what a stream says while it is finishing', async () => {
    // Node says `error` at any time, the finishing included; a writer
    // that is done before the stream is would miss it.
    const listeners: Record<string, ((error?: unknown) => void)[]> = {
      error: [],
      finish: [],
    };
    const wb = new stream.xlsx.WorkbookWriter({
      stream: {
        write: () => true,
        end() {
          for (const handler of listeners['error'] ?? [])
            handler(new Error('could not finish'));
        },
        on: (event, handler) => void listeners[event]?.push(handler),
        once: (event, handler) => void listeners[event]?.push(handler),
      },
    });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await expect(wb.commit()).rejects.toThrow(/could not finish/);
  });

  it('keeps what went wrong while a row was waiting', async () => {
    // Nothing reads what the writer puts out here, so the rows pile up
    // waiting for it to be taken; stopping the writer lets each of them
    // go, and what stopped it is what the commit throws.
    const wb = new stream.xlsx.WorkbookWriter({ stream: sink() });
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 3000; row++)
      ws.addRow([row, `row ${row} of the sheet`]).commit();
    await wb.core.abort(new Error('stopped'));
    for (let turn = 0; turn < 5; turn++)
      await new Promise((go) => setTimeout(go, 1));
    await expect(wb.commit()).rejects.toThrow(/stopped/);
  });

  it('throws what went wrong where it can be thrown', async () => {
    // A row is handed over as it is committed and nothing is awaited, so
    // what goes wrong on the way out is kept and thrown by the next call
    // that can carry it.
    const broken: WritableLike = {
      write() {
        throw new Error('the pipe is gone');
      },
      end() {},
    };
    const wb = new stream.xlsx.WorkbookWriter({ stream: broken });
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 2000; row++) ws.addRow([row, 'text']).commit();
    ws.commit();
    await expect(wb.commit()).rejects.toThrow(/the pipe is gone/);
    for (let turn = 0; turn < 5; turn++)
      await new Promise((go) => setTimeout(go, 1));
  });
});

describe('where a streamed sheet breaks the printed page', () => {
  it('writes the breaks a committed row was given', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    let fourth;
    for (let row = 1; row <= 12; row++) {
      const held = ws.addRow([row]);
      held.commit();
      // `<rowBreaks>` is written after the rows, so a row that has gone
      // out can still say the page breaks below it.
      if (row === 4 || row === 8) held.addPageBreak();
      if (row === 4) fourth = held;
    }
    fourth!.addPageBreak(2, 5);
    expect(ws.rowBreaks).toEqual([
      { id: 4, max: 16383, man: 1 },
      { id: 4, max: 4, man: 1, min: 1 },
      { id: 8, max: 16383, man: 1 },
    ]);
    ws.commit();
    await wb.commit();
    expect(sheetOf(out.bytes())).toContain(
      '<rowBreaks count="3" manualBreakCount="3">' +
        '<brk id="4" max="16383" man="1"/>' +
        '<brk id="4" min="1" max="4" man="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
    // ExcelJS's own streaming sheet writes the same element, but for
    // `max`: it writes 16838 (4.4.0, 2026-12-05 measured). It loses the
    // breaks on the way back in, as its buffered reader does.
    const back = new Workbook();
    await back.xlsx.load(out.bytes().slice().buffer as ArrayBuffer);
    expect(back.getWorksheet('S')!.rowBreaks).toHaveLength(3);
  });

  it('refuses a break a committed sheet would not write', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    const row = ws.addRow([1]);
    ws.commit();
    expect(() => row.addPageBreak()).toThrow(
      /sheet "S" is already committed, so a page break on row 1 would not be written/,
    );
    await wb.commit();
    expect(sheetOf(out.bytes())).not.toContain('<rowBreaks');
  });
  it('says what it holds of its rules, its protection and its block', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    // Nothing yet: ExcelJS's `Range` reads the empty block as `A1:A1`.
    expect(ws.dimensions.model).toEqual({
      top: 0,
      left: 0,
      bottom: 0,
      right: 0,
    });
    expect(ws.sheetProtection).toBeUndefined();
    expect(ws.conditionalFormatting).toEqual([]);
    expect(ws.dataValidations.model).toEqual({});

    ws.addRow(['a', 'b']).commit();
    ws.getCell('C3').value = 3;
    // The rows written out are counted with the ones still held:
    // ExcelJS's streaming sheet never fills this in and says the empty
    // block however many rows have gone (4.4.0 measured, 2026-12-08).
    expect(String(ws.dimensions)).toBe('A1:C3');

    // A rule may be put on a row that has already gone out: the file
    // keeps the rules of a sheet after its rows.
    ws.dataValidations.add('A1', {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    });
    ws.addConditionalFormatting({
      ref: 'A1:A2',
      rules: [
        {
          type: 'expression',
          formulae: ['A1>1'],
          style: { font: { bold: true } },
        },
      ],
    });
    await ws.protect('pw', { spinCount: 1000 });
    expect(ws.sheetProtection).toMatchObject({ sheet: true, spinCount: 1000 });
    // A handle on the sheet, as ExcelJS's is: what is written on it
    // reaches the file.
    ws.sheetProtection!.formatCells = true;
    expect(ws.sheetProtection).toMatchObject({ formatCells: true });
    // A password the file could not hold is refused where it is given,
    // not at the commit the caller has already walked away from.
    expect(() => {
      ws.sheetProtection = {
        sheet: true,
        algorithmName: 'SHA-512',
        hashValue: 'aGk=',
      };
    }).toThrow(/algorithm, hash and spinCount/);
    expect(ws.dataValidations.model).toEqual({
      A1: { type: 'list', allowBlank: true, formulae: ['"a,b"'] },
    });
    expect(ws.conditionalFormatting).toEqual([
      {
        ref: 'A1:A2',
        rules: [
          {
            type: 'expression',
            formulae: ['A1>1'],
            style: { font: { bold: true } },
          },
        ],
      },
    ]);
    // What it hands back is a reading, not the array ExcelJS writes
    // from: pushing a rule there would never reach the file.
    expect(() =>
      (ws.conditionalFormatting as ConditionalFormattingLike[]).push({
        ref: 'B1',
        rules: [],
      }),
    ).toThrow(TypeError);
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    const read = back.getWorksheet('S')!;
    expect(String(read.dimensions)).toBe('A1:C3');
    expect(read.sheetProtection).toMatchObject({
      sheet: true,
      spinCount: 1000,
      formatCells: true,
    });
    expect(read.dataValidations.model).toEqual({
      A1: { type: 'list', allowBlank: true, formulae: ['"a,b"'] },
    });
    expect(read.conditionalFormattings).toMatchObject([{ ref: 'A1:A2' }]);
  });

  it('refuses what a committed sheet would not write', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow(['a']).commit();
    ws.commit();
    await wb.commit();
    // The rules, the protection and the validations are all written
    // after the rows, so a sheet that is already written has nowhere
    // to put them: each says so rather than taking it and dropping it.
    expect(() => ws.addConditionalFormatting({ ref: 'A1', rules: [] })).toThrow(
      /already committed/,
    );
    expect(() => ws.removeConditionalFormatting()).toThrow(/already committed/);
    await expect(ws.protect('pw')).rejects.toThrow(/already committed/);
    expect(() => ws.unprotect()).toThrow(/already committed/);
    expect(() => {
      ws.sheetProtection = { sheet: true };
    }).toThrow(/already committed/);
    expect(() =>
      ws.dataValidations.add('A1', { type: 'list', formulae: [] }),
    ).toThrow(/already committed/);
    expect(() => {
      ws.dataValidations.model = { A1: { type: 'list', formulae: [] } };
    }).toThrow(/already committed/);
    expect(() => ws.dataValidations.remove('A1')).toThrow(/already committed/);
    // What it said before it was committed it still says.
    expect(String(ws.dimensions)).toBe('A1:A1');
  });

  it('reads back the rule it writes, however the rule was handed over', async () => {
    /** The same rule, wrapped in proxies all the way down. */
    const proxied = (value: unknown): unknown => {
      if (typeof value !== 'object' || value === null) return value;
      if (Array.isArray(value)) return new Proxy(value.map(proxied), {});
      return new Proxy(
        Object.fromEntries(
          Object.entries(value).map(([key, one]) => [key, proxied(one)]),
        ),
        {},
      );
    };
    const rule = (): ConditionalFormattingLike => ({
      ref: 'A1',
      rules: [
        {
          type: 'expression',
          formulae: ['A1>0'],
          style: { font: { bold: true } },
        },
      ],
    });
    /** A rule said through getters, as a class of the caller's would say it. */
    class Said implements ConditionalFormattingLike {
      constructor(private readonly held: ConditionalFormattingLike) {}
      get ref(): string {
        return this.held.ref;
      }
      get rules(): ConditionalFormattingLike['rules'] {
        return this.held.rules;
      }
    }
    /** A style said through getters, one level under the rule. */
    class Bold {
      get font(): { bold: boolean } {
        return { bold: true };
      }
    }
    const nested = rule();
    nested.rules[0]!.style = new Bold();
    const given: ConditionalFormattingLike[] = [
      new Proxy(rule(), {}),
      new Said(rule()),
      proxied(rule()) as ConditionalFormattingLike,
      nested,
    ];
    for (const cf of given) {
      const out = sink();
      const wb = new stream.xlsx.WorkbookWriter({ stream: out });
      const ws = wb.addWorksheet('S');
      ws.addRow([1]).commit();
      ws.addConditionalFormatting(cf);
      ws.commit();
      await wb.commit();

      const back = new Workbook();
      await back.xlsx.load(out.bytes());
      const written = back.getWorksheet('S')!.conditionalFormattings;
      // What the sheet says it was told is what the file holds: the
      // reading is made by reading the rule the same way the writing
      // does, so a proxy or a getter cannot part the two. The core
      // numbers the rules as it writes them, so the file alone has the
      // priority — as it has on a sheet held in memory.
      expect(ws.conditionalFormatting).toEqual([
        { ref: 'A1', rules: [rule().rules[0]] },
      ]);
      expect(written).toMatchObject([
        { ref: 'A1', rules: [{ ...rule().rules[0], priority: 1 }] },
      ]);
    }
  });

  it('asks the sheet for a row’s columns once as it writes the row', async () => {
    const { Workbook: CoreWorkbook } = await import('@xcelljs/core');
    const held = new CoreWorkbook().addSheet('x');
    const sheets = Object.getPrototypeOf(held) as {
      rowCells(row: number): readonly number[];
    };
    const asked = vi.spyOn(sheets, 'rowCells');
    try {
      const out = sink();
      const wb = new stream.xlsx.WorkbookWriter({ stream: out });
      const ws = wb.addWorksheet('S');
      for (let at = 1; at <= 10; at++) ws.addRow([at, at * 2]).commit();
      ws.commit();
      await wb.commit();
      // Writing a row reads its columns; the block the sheet covers is
      // worked out from the same reading rather than from one of its own.
      expect(asked.mock.calls.length).toBe(20);
    } finally {
      asked.mockRestore();
    }
  });

  it('reads a rule that says something new each time it is asked, once', async () => {
    let reads = 0;
    const cf: ConditionalFormattingLike = {
      // A getter of the caller's that answers differently each time it
      // is asked — a counter, a clock, a value worked out afresh.
      get ref() {
        reads += 1;
        return reads === 1 ? 'A1' : 'C3';
      },
      rules: [
        {
          type: 'expression',
          get formulae() {
            reads += 1;
            return [`${reads}>1`];
          },
        },
      ],
    };
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.addConditionalFormatting(cf);
    const said = ws.conditionalFormatting;
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    // The rule is read once and the writing is made from that reading,
    // so the second answer never reaches either side.
    expect(said).toEqual([
      { ref: 'A1', rules: [{ type: 'expression', formulae: ['2>1'] }] },
    ]);
    expect(back.getWorksheet('S')!.conditionalFormattings).toMatchObject([
      { ref: 'A1', rules: [{ type: 'expression', formulae: ['2>1'] }] },
    ]);
  });

  it('refuses a rule it cannot read in the words it always used', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    const given =
      (cf: unknown): (() => void) =>
      () =>
        ws.addConditionalFormatting(cf as ConditionalFormattingLike);
    // Reading the rule first changes nothing about what is refused:
    // the plan is made from the reading, and it says what it says.
    expect(given(null)).toThrow(/must be an object/);
    expect(given({ ref: 1, rules: [] })).toThrow(/needs a ref, not 1/);
    expect(given({ ref: '  ', rules: [] })).toThrow(/needs a ref/);
    expect(given({ ref: 'A1', rules: 'nope' })).toThrow(/needs rules/);
    expect(given({ ref: 'A1', rules: [] })).toThrow(/needs rules/);
    expect(given({ ref: 'A1', rules: [null] })).toThrow(
      /rule 0 .* must be an object/,
    );
    expect(given({ ref: 'A1', rules: [{ type: 'nope' }] })).toThrow(/`nope`/);
    // A key no rule carries is still named and refused, although the
    // reading is made before the plan is.
    expect(
      given({
        ref: 'A1',
        rules: [{ type: 'expression', formulae: ['TRUE'], bogus: 1 }],
      }),
    ).toThrow(/`bogus`/);
    // A rule that holds itself is named rather than read round and
    // round, as it is on a sheet held in memory.
    const round: Record<string, unknown> = {
      type: 'expression',
      formulae: ['TRUE'],
    };
    round['self'] = round;
    expect(given({ ref: 'A1', rules: [round] })).toThrow(/`self`/);
    ws.commit();
    await wb.commit();
    // Nothing of what was refused reached the file.
    expect(sheetOf(out.bytes())).not.toContain('<conditionalFormatting');
  });

  it('takes a rule whose class says its values, keys and all', async () => {
    // What a class says through a getter is not a key it was given, so
    // it is read and not counted: a rule of a caller's own class goes
    // in here as it does on a sheet held in memory, whatever else that
    // class says.
    class Bold {
      get font(): { bold: boolean } {
        return { bold: true };
      }
      get label(): string {
        return 'x';
      }
    }
    class Rule {
      readonly type = 'expression';
      readonly style = new Bold();
      get formulae(): string[] {
        return ['TRUE'];
      }
      get label(): string {
        return 'x';
      }
    }
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    const rule = new Rule();
    // A value put on the rule itself wins over the one its class says
    // through a getter, as it does when the rule is read by name.
    Object.defineProperty(rule, 'formulae', {
      value: ['A1>0'],
      enumerable: true,
    });
    ws.addConditionalFormatting({ ref: 'A1', rules: [rule] });
    expect(ws.conditionalFormatting).toMatchObject([
      { ref: 'A1', rules: [{ type: 'expression', formulae: ['A1>0'] }] },
    ]);
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.getWorksheet('S')!.conditionalFormattings).toMatchObject([
      {
        ref: 'A1',
        rules: [
          {
            type: 'expression',
            formulae: ['A1>0'],
            style: { font: { bold: true } },
          },
        ],
      },
    ]);
  });

  it('says what the workbook says about itself, and writes it last', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    // The rows go out first; `docProps/core.xml` and `<bookViews>` are
    // written with the last parts, so these may be said after them.
    ws.addRow([1]).commit();
    wb.creator = 'Me';
    wb.lastModifiedBy = 'You';
    wb.created = new Date('2020-01-02T03:04:05Z');
    wb.modified = new Date('2021-02-03T04:05:06Z');
    wb.lastPrinted = new Date('2022-03-04T05:06:07Z');
    wb.language = 'ko-KR';
    wb.revision = 7;
    wb.contentStatus = 'Draft';
    wb.title = 'T';
    wb.subject = 'S';
    wb.keywords = 'k';
    wb.category = 'c';
    wb.description = 'd';
    wb.company = 'Acme';
    wb.manager = '홍길동';
    wb.views = [{ x: 10, y: 20, width: 1000, height: 2000, activeTab: 0 }];
    // It says back what it was told, as the document workbook does.
    expect({
      creator: wb.creator,
      lastModifiedBy: wb.lastModifiedBy,
      created: wb.created,
      modified: wb.modified,
      lastPrinted: wb.lastPrinted,
      language: wb.language,
      revision: wb.revision,
      contentStatus: wb.contentStatus,
      title: wb.title,
      subject: wb.subject,
      keywords: wb.keywords,
      category: wb.category,
      description: wb.description,
      company: wb.company,
      manager: wb.manager,
    }).toEqual({
      creator: 'Me',
      lastModifiedBy: 'You',
      created: new Date('2020-01-02T03:04:05Z'),
      modified: new Date('2021-02-03T04:05:06Z'),
      lastPrinted: new Date('2022-03-04T05:06:07Z'),
      language: 'ko-KR',
      revision: 7,
      contentStatus: 'Draft',
      title: 'T',
      subject: 'S',
      keywords: 'k',
      category: 'c',
      description: 'd',
      company: 'Acme',
      manager: '홍길동',
    });
    expect(wb.views).toMatchObject([{ x: 10, y: 20 }]);
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect({
      creator: back.creator,
      lastModifiedBy: back.lastModifiedBy,
      created: back.created,
      modified: back.modified,
      lastPrinted: back.lastPrinted,
      language: back.language,
      revision: back.revision,
      contentStatus: back.contentStatus,
      title: back.title,
      subject: back.subject,
      keywords: back.keywords,
      category: back.category,
      description: back.description,
      company: back.company,
      manager: back.manager,
    }).toEqual({
      creator: 'Me',
      lastModifiedBy: 'You',
      created: new Date('2020-01-02T03:04:05Z'),
      modified: new Date('2021-02-03T04:05:06Z'),
      lastPrinted: new Date('2022-03-04T05:06:07Z'),
      language: 'ko-KR',
      revision: 7,
      contentStatus: 'Draft',
      title: 'T',
      subject: 'S',
      keywords: 'k',
      category: 'c',
      description: 'd',
      company: 'Acme',
      manager: '홍길동',
    });
    expect(back.views).toMatchObject([
      { x: 10, y: 20, width: 1000, height: 2000, activeTab: 0 },
    ]);
  });

  it('writes nothing about itself where it was told nothing', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();
    // The document workbook writes `docProps/core.xml` only where it
    // has something to say, and so does this one. ExcelJS always writes
    // the part, with itself as the creator (4.4.0 measured, 2026-12-11).
    expect(streamedPartOf(out.bytes(), 'docProps/core.xml')).toBeUndefined();
    expect(streamedPartOf(out.bytes(), 'docProps/app.xml')).toBeUndefined();
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.creator).toBeUndefined();
    expect(back.company).toBeUndefined();
  });

  it('writes the company and the manager where only those are said', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.company = 'Acme';
    wb.manager = '홍길동';
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();
    // `docProps/app.xml` alone, with nothing said for `core.xml` — and
    // what it holds is what the document workbook writes, word for
    // word. ExcelJS writes the part always, but leaves `<Company>`
    // empty and says nothing of the manager (4.4.0 measured,
    // 2026-12-11), so both are lost there.
    expect(streamedPartOf(out.bytes(), 'docProps/core.xml')).toBeUndefined();
    const said = new Workbook();
    said.addWorksheet('S').addRow([1]);
    said.company = 'Acme';
    said.manager = '홍길동';
    const document = new Uint8Array(
      (await said.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    expect(streamedPartOf(out.bytes(), 'docProps/app.xml')).toBe(
      streamedPartOf(document, 'docProps/app.xml'),
    );
    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect({ company: back.company, manager: back.manager }).toEqual({
      company: 'Acme',
      manager: '홍길동',
    });
  });

  it('refuses what it says about itself once it is committed', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();
    // The parts are written; what is said now would not reach the file.
    // ExcelJS takes all of these into its model and writes none of them
    // (4.4.0 measured, 2026-12-11).
    expect(() => {
      wb.creator = 'Late';
    }).toThrow(/already committed/);
    expect(() => {
      wb.company = 'Late';
    }).toThrow(/already committed/);
    expect(() => {
      wb.manager = 'Late';
    }).toThrow(/already committed/);
    expect(() => {
      wb.title = 'Late';
    }).toThrow(/already committed/);
    expect(() => {
      wb.created = new Date();
    }).toThrow(/already committed/);
    expect(() => {
      wb.views = [];
    }).toThrow(/already committed/);
  });

  it('opens in the windows a sheet of it is a view of', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [
      { x: 0, y: 0, width: 100, height: 100 },
      { x: 0, y: 0, width: 200, height: 200 },
    ];
    const ws = wb.addWorksheet('S');
    // The sheet is a view of the second window, and its views go out
    // ahead of its rows: the workbook must already be opening in two.
    ws.views = [{ workbookViewId: 1 }];
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.views).toHaveLength(2);
    expect(back.getWorksheet('S')!.views[0]).toMatchObject({
      workbookViewId: 1,
    });
  });

  it('refuses a window picking a tab the workbook has not got', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [{ x: 0, y: 0, width: 100, height: 100, activeTab: 3 }];
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    // How many sheets there are is known at the commit, and not before.
    // The document workbook says the same of the same workbook.
    await expect(wb.commit()).rejects.toThrow(/picks tab 3/);
  });

  it('asks a window what it says once, and says that back', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    let reads = 0;
    wb.views = [
      {
        x: 0,
        y: 0,
        height: 100,
        get width() {
          reads += 1;
          return reads === 1 ? 200 : 300;
        },
      },
    ];
    expect(reads).toBe(1);
    expect(wb.views).toEqual([{ x: 0, y: 0, width: 200, height: 100 }]);
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    // What it said once is what the file says: the reading and the
    // file cannot disagree.
    expect(back.views![0]!.width).toBe(200);
  });

  it('gives back what a window says through its class', async () => {
    class Window {
      x = 0;
      y = 0;
      height = 100;
      get width(): number {
        return 777;
      }
    }
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [new Window()];
    expect(wb.views).toEqual([{ x: 0, y: 0, width: 777, height: 100 }]);
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.views![0]!.width).toBe(777);
  });

  it('opens in the windows it opened in where one is turned down', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [
      { x: 0, y: 0, width: 100, height: 100 },
      { x: 0, y: 0, width: 200, height: 200 },
    ];
    const ws = wb.addWorksheet('S');
    ws.views = [{ workbookViewId: 1 }];
    ws.addRow([1]).commit();
    // The writer has opened the sheet on the second window, so closing
    // it is turned down — and the workbook goes on saying what it says.
    expect(() => {
      wb.views = [{ x: 0, y: 0, width: 100, height: 100 }];
    }).toThrow(/window 1/);
    expect(wb.views).toHaveLength(2);
    expect(() => (wb.views = 'wide' as never)).toThrow(
      /workbook views must be an array/,
    );
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.views).toHaveLength(2);
  });

  it('keeps a window named by a sheet whose rows are still to come', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [
      { x: 0, y: 0, width: 100, height: 100 },
      { x: 0, y: 0, width: 200, height: 200 },
    ];
    const ws = wb.addWorksheet('S');
    ws.views = [{ workbookViewId: 1 }];
    // Not a row written yet, so the writer has not been told which
    // window the sheet is of — but the workbook has, and it is the one
    // asked first, so the window stays in both.
    expect(() => {
      wb.views = [{ x: 0, y: 0, width: 100, height: 100 }];
    }).toThrow(/window 1/);
    expect(wb.views).toHaveLength(2);
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();

    const back = new Workbook();
    await back.xlsx.load(out.bytes());
    expect(back.views).toHaveLength(2);
  });

  it('hands its windows back frozen, as the workbook does', async () => {
    const out = sink();
    const wb = new stream.xlsx.WorkbookWriter({ stream: out });
    wb.views = [{ x: 0, y: 0, width: 100, height: 100 }];
    // Read-only where it is written as well as where it is run.
    // @ts-expect-error the windows are read-only
    expect(() => wb.views!.push({ x: 1 })).toThrow(TypeError);
    const ws = wb.addWorksheet('S');
    ws.addRow([1]).commit();
    ws.commit();
    await wb.commit();
  });
});
