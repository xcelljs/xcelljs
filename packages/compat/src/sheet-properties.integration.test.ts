import { PassThrough } from 'node:stream';
import { describe, expect, it } from 'vitest';

import { applyProperties } from './sheet-properties';
import { stream } from './stream';
import { partOf, repack, unpackStreamed } from './testing/package';
import { Workbook } from './workbook';

const SHEET = 'xl/worksheets/sheet1.xml';

function sheetPr(xml: string): string | undefined {
  return (/<sheetPr[^]*?<\/sheetPr>|<sheetPr[^>]*\/>/.exec(xml) ?? [])[0];
}

function sheetFormatPr(xml: string): string | undefined {
  return (/<sheetFormatPr[^>]*\/>/.exec(xml) ?? [])[0];
}

describe('a sheet given properties', () => {
  it('writes them and reads them back as ExcelJS names them', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('sheet', {
      properties: { tabColor: { argb: 'FF00FF00' } },
    });
    ws.properties.outlineLevelCol = 2;
    ws.properties.defaultRowHeight = 20;
    ws.properties.defaultColWidth = 12;
    ws.properties.outlineProperties = {
      summaryBelow: false,
      summaryRight: false,
    };
    const bytes = await wb.xlsx.writeBuffer();
    const xml = partOf(bytes, SHEET)!;
    expect(sheetPr(xml)).toBe(
      '<sheetPr><tabColor rgb="FF00FF00"/><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>',
    );
    expect(sheetFormatPr(xml)).toBe(
      '<sheetFormatPr defaultRowHeight="20" outlineLevelCol="2" customHeight="1" defaultColWidth="12"/>',
    );

    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect({ ...back.getWorksheet('sheet')!.properties }).toEqual({
      tabColor: { argb: 'FF00FF00' },
      outlineLevelCol: 2,
      outlineLevelRow: 0,
      defaultRowHeight: 20,
      defaultColWidth: 12,
      outlineProperties: { summaryBelow: false, summaryRight: false },
    });
  });

  it('leaves no sheetPr behind when the tab colour is taken off', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('sheet', {
      properties: { tabColor: { argb: 'FF00FF00' } },
    });
    ws.properties.tabColor = undefined;
    expect(
      sheetPr(partOf(await wb.xlsx.writeBuffer(), SHEET)!),
    ).toBeUndefined();
  });

  it('refuses to have the whole bucket put back', () => {
    const ws = new Workbook().addWorksheet('sheet');
    expect(() => {
      ws.properties = { outlineLevelRow: 1 };
    }).toThrow(/one by one/);
  });

  it('refuses a name it does not carry, and adds the sheet all the same', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addWorksheet('sheet', { properties: { nope: 1 } } as never),
    ).toThrow(/`nope`/);
    expect(wb.getWorksheet('sheet')).toBeDefined();
  });

  it('leaves a height it could not have unsaid behind on the sheet', async () => {
    // A file whose sheet names no `<sheetFormatPr>`: the height the
    // bucket then writes cannot be taken back off, so it stays where
    // every other name is put back.
    const first = new Workbook();
    first.addWorksheet('sheet').getCell('A1').value = 1;
    const stripped = repack(await first.xlsx.writeBuffer(), {
      [SHEET]: (bytes) =>
        new TextEncoder().encode(
          new TextDecoder().decode(bytes).replace(/<sheetFormatPr[^>]*\/>/, ''),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(stripped);
    const ws = wb.getWorksheet('sheet')!;
    expect(ws.properties.defaultRowHeight).toBeUndefined();
    expect(() =>
      applyProperties(ws.properties, {
        tabColor: { argb: 'FF00FF00' },
        defaultRowHeight: 20,
        defaultColWidth: -1,
      }),
    ).toThrow(/default column width/);
    expect(ws.properties.tabColor).toBeUndefined();
    expect(ws.properties.defaultRowHeight).toBe(20);
  });

  it('carries dyDescent out of a streamed sheet', async () => {
    const out = new PassThrough();
    const chunks: Buffer[] = [];
    out.on('data', (chunk: Buffer) => chunks.push(chunk));
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = writer.addWorksheet('S', { properties: { dyDescent: 0.3 } });
    expect(ws.properties.dyDescent).toBe(0.3);
    // A sheet being written has none yet, so taking it off asks for
    // nothing — and does not reach the writer, which takes a number.
    const bare = writer.addWorksheet('T', { properties: { dyDescent: 0.4 } });
    bare.properties.dyDescent = undefined;
    expect(bare.properties.dyDescent).toBeUndefined();
    bare.addRow([1]).commit();
    await bare.commit();
    ws.addRow([1]).commit();
    await ws.commit();
    await writer.commit();
    const back = new Workbook();
    await back.xlsx.load(new Uint8Array(Buffer.concat(chunks)));
    expect(back.getWorksheet('S')!.properties.dyDescent).toBe(0.3);
    expect(back.getWorksheet('T')!.properties.dyDescent).toBeUndefined();
  });

  it('keeps a sheet the stream could not give its properties to', async () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    expect(() =>
      writer.addWorksheet('sheet', {
        properties: { tabColor: { argb: 'FF00FF00' }, defaultRowHeight: -1 },
      }),
    ).toThrow(/default row height/);
    const sheet = writer.getWorksheet('sheet');
    expect(sheet).toBeDefined();
    expect(sheet!.properties.tabColor).toBeUndefined();
    // The name is taken either way, as it is on a plain workbook.
    expect(() => writer.addWorksheet('sheet')).toThrow(/already exists/);
    await writer.commit();
  });

  it('refuses a streamed sheet’s properties once a row has gone out', async () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = writer.addWorksheet('sheet');
    // A bucket kept from before the rows writes through to the same
    // sheet, so the refusal has to be on the bucket, not on the getter.
    const held = ws.properties;
    ws.addRow([1]).commit();
    expect(() => (ws.properties.tabColor = { argb: 'FFFF0000' })).toThrow(
      /before its rows/,
    );
    expect(() => (held.tabColor = { argb: 'FFFF0000' })).toThrow(
      /before its rows/,
    );
    await ws.commit();
    await writer.commit();
  });

  it('carries an emptied property over as emptied', async () => {
    const out = new PassThrough();
    const chunks: Buffer[] = [];
    const done = new Promise<void>((resolve) => {
      out.on('data', (chunk: Buffer) => chunks.push(chunk));
      out.on('end', () => resolve());
    });
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = writer.addWorksheet('sheet', {
      properties: { tabColor: { argb: 'FFFF0000' }, defaultColWidth: 20 },
    });
    ws.properties.tabColor = undefined;
    ws.properties.defaultColWidth = undefined;
    ws.addRow([1]).commit();
    await ws.commit();
    await writer.commit();
    await done;
    const xml = new TextDecoder().decode(
      unpackStreamed(Buffer.concat(chunks)).find(
        (entry) => entry.name === SHEET,
      )!.bytes,
    );
    expect(sheetPr(xml)).toBeUndefined();
    expect(sheetFormatPr(xml)).toBe('<sheetFormatPr defaultRowHeight="15"/>');
  });

  it('carries a streamed sheet’s properties out before its rows', async () => {
    const out = new PassThrough();
    const chunks: Buffer[] = [];
    const done = new Promise<void>((resolve) => {
      out.on('data', (chunk: Buffer) => chunks.push(chunk));
      out.on('end', () => resolve());
    });
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = writer.addWorksheet('sheet', {
      properties: { outlineLevelCol: 1, tabColor: { argb: 'FFFF0000' } },
    });
    ws.properties.defaultRowHeight = 22;
    ws.properties.defaultColWidth = 10;
    ws.properties.outlineLevelRow = 3;
    ws.properties.outlineProperties = { summaryBelow: false };
    ws.addRow([1]).commit();
    await ws.commit();
    await writer.commit();
    await done;
    const bytes = Buffer.concat(chunks);
    const xml = new TextDecoder().decode(
      unpackStreamed(bytes).find((entry) => entry.name === SHEET)!.bytes,
    );
    expect(sheetPr(xml)).toBe(
      '<sheetPr><tabColor rgb="FFFF0000"/><outlinePr summaryBelow="0" summaryRight="1"/></sheetPr>',
    );
    expect(sheetFormatPr(xml)).toBe(
      '<sheetFormatPr defaultRowHeight="22" outlineLevelCol="1" customHeight="1" defaultColWidth="10" outlineLevelRow="3"/>',
    );
  });
});

describe('dyDescent', () => {
  it('writes it as ExcelJS does, and reads a file that has one', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S', { properties: { dyDescent: 0.3 } });
    ws.getCell('A1').value = 1;
    expect(ws.properties.dyDescent).toBe(0.3);
    // ExcelJS declares `x14ac` on the `<worksheet>` and writes the
    // attribute here (4.4.0, 2026-12-04); compat declares it on this
    // element instead, which says the same and leaves the sheet's own
    // start tag as it was.
    const written = partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      SHEET,
    )!;
    expect(written).toContain('x14ac:dyDescent="0.3"');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.properties.dyDescent).toBe(0.3);
  });
});
