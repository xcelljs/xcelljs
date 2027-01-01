/**
 * Printing through the compat surface, against what ExcelJS 4.4.0 gave for
 * the same code (measured 2026-11-26).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

const SHEET = 'xl/worksheets/sheet1.xml';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('a sheet that has not been told how to print', () => {
  it('reads as Excel’s own defaults', () => {
    const ws = new Workbook().addWorksheet('S');
    // The same values ExcelJS gives for a fresh sheet.
    expect({ ...ws.pageSetup.margins }).toEqual({
      left: 0.7,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    });
    expect([
      ws.pageSetup.orientation,
      ws.pageSetup.fitToPage,
      ws.pageSetup.pageOrder,
      ws.pageSetup.blackAndWhite,
      ws.pageSetup.draft,
      ws.pageSetup.cellComments,
      ws.pageSetup.errors,
      ws.pageSetup.scale,
      ws.pageSetup.fitToWidth,
      ws.pageSetup.fitToHeight,
      ws.pageSetup.showRowColHeaders,
      ws.pageSetup.showGridLines,
      ws.pageSetup.horizontalCentered,
      ws.pageSetup.verticalCentered,
    ]).toEqual([
      'portrait',
      false,
      'downThenOver',
      false,
      false,
      'None',
      'displayed',
      100,
      1,
      1,
      false,
      false,
      false,
      false,
    ]);
    expect([
      ws.pageSetup.paperSize,
      ws.pageSetup.firstPageNumber,
      ws.pageSetup.printArea,
      ws.pageSetup.printTitlesRow,
      ws.pageSetup.printTitlesColumn,
    ]).toEqual([undefined, undefined, undefined, undefined, undefined]);
    expect([
      ws.headerFooter.oddHeader,
      ws.headerFooter.oddFooter,
      ws.headerFooter.evenHeader,
      ws.headerFooter.evenFooter,
      ws.headerFooter.firstHeader,
      ws.headerFooter.firstFooter,
      ws.headerFooter.differentFirst,
      ws.headerFooter.differentOddEven,
    ]).toEqual([null, null, null, null, null, null, false, false]);
  });
});

describe('the page setup handle', () => {
  it('writes through to the sheet, field by field', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup.orientation = 'landscape';
    ws.pageSetup.paperSize = 9;
    ws.pageSetup.scale = 80;
    ws.pageSetup.pageOrder = 'overThenDown';
    ws.pageSetup.blackAndWhite = true;
    ws.pageSetup.draft = true;
    ws.pageSetup.firstPageNumber = 3;
    ws.pageSetup.cellComments = 'atEnd';
    ws.pageSetup.errors = 'dash';
    ws.pageSetup.horizontalCentered = true;
    ws.pageSetup.verticalCentered = true;
    ws.pageSetup.showRowColHeaders = true;
    ws.pageSetup.showGridLines = true;

    const back = (await reread(wb)).getWorksheet('S')!;
    expect([
      back.pageSetup.orientation,
      back.pageSetup.paperSize,
      back.pageSetup.scale,
      back.pageSetup.pageOrder,
      back.pageSetup.blackAndWhite,
      back.pageSetup.draft,
      back.pageSetup.firstPageNumber,
      back.pageSetup.cellComments,
      back.pageSetup.errors,
      back.pageSetup.horizontalCentered,
      back.pageSetup.verticalCentered,
      back.pageSetup.showRowColHeaders,
      back.pageSetup.showGridLines,
    ]).toEqual([
      'landscape',
      9,
      80,
      'overThenDown',
      true,
      true,
      3,
      'atEnd',
      'dash',
      true,
      true,
      true,
      true,
    ]);
  });

  it('writes a margin on its own, as ExcelJS lets one', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    // ExcelJS keeps `ws.pageSetup.margins.left = 0.5` and writes the rest
    // as they were (4.4.0 measured, 2026-11-26).
    ws.pageSetup.margins.left = 0.5;
    expect(ws.pageSetup.margins.left).toBe(0.5);
    expect(ws.pageSetup.margins.right).toBe(0.7);
    const back = (await reread(wb)).getWorksheet('S')!;
    expect({ ...back.pageSetup.margins }).toEqual({
      left: 0.5,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    });
    // And the whole set at once, as the README writes it.
    ws.pageSetup.margins = {
      left: 0.1,
      right: 0.2,
      top: 0.3,
      bottom: 0.4,
      header: 0.5,
      footer: 0.6,
    };
    expect({ ...ws.pageSetup.margins }).toEqual({
      left: 0.1,
      right: 0.2,
      top: 0.3,
      bottom: 0.4,
      header: 0.5,
      footer: 0.6,
    });
  });

  it('fits the sheet to a number of pages', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup.fitToPage = true;
    ws.pageSetup.fitToHeight = 5;
    ws.pageSetup.fitToWidth = 7;
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([
      back.pageSetup.fitToPage,
      back.pageSetup.fitToHeight,
      back.pageSetup.fitToWidth,
    ]).toEqual([true, 5, 7]);
  });

  it('is replaced whole when the whole of it is assigned', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup.scale = 80;
    ws.pageSetup.margins.left = 0.5;
    ws.pageSetup = { orientation: 'landscape' };
    expect(ws.pageSetup.orientation).toBe('landscape');
    // Everything left out is Excel's default again, as ExcelJS's plain
    // object has it.
    expect(ws.pageSetup.scale).toBe(100);
    expect(ws.pageSetup.margins.left).toBe(0.7);
    ws.pageSetup = null;
    expect(ws.pageSetup.orientation).toBe('portrait');
  });

  it('refuses what the file has no room for', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.pageSetup.scale = 1000;
    }).toThrow();
    expect(ws.pageSetup.scale).toBe(100);
  });

  it('says so for the parts of it compat does not carry', () => {
    const setup = new Workbook().addWorksheet('S').pageSetup as unknown;
    // ExcelJS never writes a `<brk>` from these two and never fills them
    // when it loads a file, so they are its own model and nothing else.
    for (const name of ['rowBreaks', 'colBreaks'])
      expect(() => (setup as Record<string, unknown>)[name]).toThrow(
        /does not support/,
      );
  });

  it('copies a loaded ExcelJS setup without turning the printer off', async () => {
    // What ExcelJS 4.4.0 hands over for a file it has just loaded
    // (measured 2026-12-06): it reads a sheet with no
    // `usePrinterDefaults` attribute as `false`, and writing that same
    // object back it writes no such attribute.
    const given = {
      fitToPage: false,
      orientation: 'landscape',
      horizontalDpi: 4294967295,
      verticalDpi: 4294967295,
      pageOrder: 'downThenOver',
      blackAndWhite: false,
      draft: false,
      cellComments: 'None',
      errors: 'displayed',
      scale: 100,
      fitToWidth: 1,
      fitToHeight: 1,
      firstPageNumber: 1,
      useFirstPageNumber: false,
      usePrinterDefaults: false,
      copies: 1,
    } as const;
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup = { ...given };
    const setup = partOf(await wb.xlsx.writeBuffer(), SHEET);
    expect(setup).not.toContain('usePrinterDefaults');
    // The flag says no first-page number, so none is written — ExcelJS
    // writes `firstPageNumber="1" useFirstPageNumber="1"` here.
    expect(setup).not.toContain('firstPageNumber');
    // The rest goes out as it was given, defaults included — as it has
    // for the settings compat carried all along.
    expect(setup).toContain(
      '<pageSetup orientation="landscape" pageOrder="downThenOver" ' +
        'cellComments="none" errors="displayed" scale="100" ' +
        'fitToWidth="1" fitToHeight="1" copies="1" ' +
        'horizontalDpi="4294967295" verticalDpi="4294967295"/>',
    );
    // A sheet that had it off keeps it off: the copy leaves this one
    // exactly as the receiving sheet had it, either way.
    const off = new Workbook();
    const offSheet = off.addWorksheet('S');
    offSheet.getCell('A1').value = 1;
    offSheet.pageSetup.usePrinterDefaults = false;
    offSheet.pageSetup = { ...given };
    expect(partOf(await off.xlsx.writeBuffer(), SHEET)).toContain(
      'usePrinterDefaults="0"',
    );
  });

  it('keeps a first page Excel counts backwards from', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup.orientation = 'portrait';
    const first = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    // Excel writes a negative first page as the unsigned number that
    // many below 2^32, so -7 is 4294967289 (MS-OI29500 §2.1.638).
    const patched = repack(first, {
      [SHEET]: (bytes) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(bytes)
            .replace(
              /<pageSetup[^>]*\/>/,
              '<pageSetup orientation="portrait" ' +
                'firstPageNumber="4294967289" useFirstPageNumber="1"/>',
            ),
        ),
    });
    const back = new Workbook();
    await back.xlsx.load(patched.slice().buffer as ArrayBuffer);
    const held = back.getWorksheet('S')!;
    expect(held.pageSetup.firstPageNumber).toBe(4294967289);
    expect(held.pageSetup.useFirstPageNumber).toBe(true);
    // Saying again what the sheet already says must not be refused.
    held.pageSetup.useFirstPageNumber = true;
    expect(partOf(await back.xlsx.writeBuffer(), SHEET)).toContain(
      'firstPageNumber="4294967289"',
    );
  });

  it('prints the copies and resolution the sheet is told', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    // What ExcelJS gives for a sheet nobody has told: one copy, the
    // last `unsignedInt` for "no resolution given", the printer's own
    // settings (the file leaves the flag off, which Excel reads as on,
    // though ExcelJS reads it as `false`), and automatic numbering.
    expect([
      ws.pageSetup.copies,
      ws.pageSetup.horizontalDpi,
      ws.pageSetup.verticalDpi,
      ws.pageSetup.usePrinterDefaults,
      ws.pageSetup.useFirstPageNumber,
    ]).toEqual([1, 4294967295, 4294967295, true, false]);
    ws.pageSetup.copies = 4;
    ws.pageSetup.horizontalDpi = 300;
    ws.pageSetup.verticalDpi = 600;
    ws.pageSetup.usePrinterDefaults = false;
    ws.pageSetup.firstPageNumber = 7;
    const setup = partOf(await wb.xlsx.writeBuffer(), SHEET);
    // Attributes stand in the order they were set; the schema asks for
    // no order among them.
    expect(setup).toContain(
      '<pageSetup copies="4" horizontalDpi="300" verticalDpi="600" ' +
        'usePrinterDefaults="0" firstPageNumber="7" ' +
        'useFirstPageNumber="1"/>',
    );
    const back = (await reread(wb)).getWorksheet('S')!;
    expect([
      back.pageSetup.copies,
      back.pageSetup.horizontalDpi,
      back.pageSetup.verticalDpi,
      back.pageSetup.usePrinterDefaults,
      back.pageSetup.useFirstPageNumber,
      back.pageSetup.firstPageNumber,
    ]).toEqual([4, 300, 600, false, true, 7]);
  });
});

describe('the printed area and titles', () => {
  it('joins several areas with `&&`, as ExcelJS writes them', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup.printArea = 'A1:G10&&A11:G20';
    ws.pageSetup.printTitlesRow = '1:3';
    ws.pageSetup.printTitlesColumn = 'A:C';
    // The file holds one name with the areas separated by commas; ExcelJS
    // writes one `_xlnm.Print_Area` per part, which is the same name twice
    // (apps/docs/migration.md).
    expect(ws.core.pageSetup.printArea).toBe('A1:G10,A11:G20');

    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.pageSetup.printArea).toBe('A1:G10&&A11:G20');
    expect(back.pageSetup.printTitlesRow).toBe('1:3');
    expect(back.pageSetup.printTitlesColumn).toBe('A:C');
  });

  it('takes one side of the titles off without the other', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup.printTitlesRow = '1:3';
    ws.pageSetup.printTitlesColumn = 'A:C';
    ws.pageSetup.printTitlesRow = undefined;
    expect(ws.pageSetup.printTitlesRow).toBeUndefined();
    expect(ws.pageSetup.printTitlesColumn).toBe('A:C');
    ws.pageSetup.printTitlesColumn = undefined;
    expect(ws.core.pageSetup.printTitles).toBeUndefined();
    ws.pageSetup.printArea = 'A1:B2';
    ws.pageSetup.printArea = undefined;
    expect(ws.pageSetup.printArea).toBeUndefined();
  });
});

describe('a file another writer made', () => {
  it('prints as its margins say, or as Excel’s do', async () => {
    // A sheet need not hold `<pageMargins>` at all.
    const wb = new Workbook();
    await wb.xlsx.load(
      await (
        await import('node:fs/promises')
      ).readFile(
        new URL('../../../fixtures/xlsx/synthetic-cells.xlsx', import.meta.url),
      ),
    );
    const ws = wb.getWorksheet(1)!;
    expect({ ...ws.pageSetup.margins }).toEqual({
      left: 0.7,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    });
  });

  it('writes one printed area, however many ExcelJS would', async () => {
    // ExcelJS writes one `_xlnm.Print_Area` per `&&` part, all with the
    // same sheet id, and Excel reads the first; compat writes one name
    // with the areas separated by commas and the references Excel's way.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.pageSetup.printArea = 'A1:G10&&A11:G20';
    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.pageSetup.printArea).toBe('A1:G10&&A11:G20');
    // One name holding both areas; that it is one `_xlnm.Print_Area`
    // with Excel's own references is checked in the core's own tests.
    expect(back.core.pageSetup.printArea).toBe('A1:G10,A11:G20');
  });
});

describe('the headers and footers', () => {
  it('write through to the sheet, one at a time', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.headerFooter.oddFooter = '&Lexceljs&C&F&RPage &P';
    ws.headerFooter.oddHeader = '&C&KCCCCCC&"Aril"52 exceljs';
    ws.headerFooter.differentFirst = true;
    ws.headerFooter.firstHeader = 'Hello Exceljs';
    ws.headerFooter.firstFooter = 'Hello World';
    ws.headerFooter.differentOddEven = true;
    ws.headerFooter.evenHeader = 'even';
    ws.headerFooter.evenFooter = 'even too';

    const back = (await reread(wb)).getWorksheet('S')!;
    expect(back.headerFooter.oddFooter).toBe('&Lexceljs&C&F&RPage &P');
    expect(back.headerFooter.oddHeader).toBe('&C&KCCCCCC&"Aril"52 exceljs');
    expect(back.headerFooter.firstHeader).toBe('Hello Exceljs');
    expect(back.headerFooter.firstFooter).toBe('Hello World');
    expect(back.headerFooter.evenHeader).toBe('even');
    expect(back.headerFooter.evenFooter).toBe('even too');
    expect(back.headerFooter.differentFirst).toBe(true);
    expect(back.headerFooter.differentOddEven).toBe(true);
  });

  it('turns the first-page flag on with the first-page text', () => {
    // ExcelJS writes `<firstHeader>` with no `differentFirst`, and Excel
    // then never shows it (4.4.0 measured, 2026-11-26); the core turns the
    // flag on so the header is the one asked for (apps/docs/migration.md).
    const ws = new Workbook().addWorksheet('S');
    ws.headerFooter.firstHeader = 'H';
    expect(ws.headerFooter.differentFirst).toBe(true);
    const other = new Workbook().addWorksheet('S');
    other.headerFooter = { firstHeader: 'H', differentFirst: false };
    expect(other.headerFooter.differentFirst).toBe(false);
  });

  it('is replaced whole when the whole of it is assigned', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.headerFooter.oddFooter = 'F';
    ws.headerFooter = { oddHeader: 'H' };
    expect(ws.headerFooter.oddHeader).toBe('H');
    expect(ws.headerFooter.oddFooter).toBeNull();
    ws.headerFooter = null;
    expect(ws.headerFooter.oddHeader).toBeNull();
    ws.headerFooter.oddHeader = 'H';
    ws.headerFooter.oddHeader = null;
    expect(ws.headerFooter.oddHeader).toBeNull();
  });
});

describe('a sheet made with printing options', () => {
  it('takes them as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('sheet', {
      pageSetup: { paperSize: 9, orientation: 'landscape' },
      headerFooter: {
        firstHeader: 'Hello Exceljs',
        firstFooter: 'Hello World',
      },
    });
    ws.getCell('A1').value = 1;
    const back = (await reread(wb)).getWorksheet('sheet')!;
    expect(back.pageSetup.paperSize).toBe(9);
    expect(back.pageSetup.orientation).toBe('landscape');
    expect(back.headerFooter.firstHeader).toBe('Hello Exceljs');
  });

  it('fits it to the pages it was given, as ExcelJS does', async () => {
    // ExcelJS works `fitToPage` out in its own constructor: on when a
    // width or a height was given and no scale was (`worksheet.js`).
    const wb = new Workbook();
    wb
      .addWorksheet('fit', {
        pageSetup: { fitToWidth: 1, fitToHeight: 0 },
      })
      .getCell('A1').value = 1;
    wb
      .addWorksheet('scaled', {
        pageSetup: { fitToWidth: 1, scale: 80 },
      })
      .getCell('A1').value = 1;
    wb
      .addWorksheet('said so', {
        pageSetup: { fitToWidth: 1, fitToPage: false },
      })
      .getCell('A1').value = 1;
    const read = await reread(wb);
    expect(read.getWorksheet('fit')!.pageSetup.fitToPage).toBe(true);
    expect(read.getWorksheet('scaled')!.pageSetup.fitToPage).toBe(false);
    expect(read.getWorksheet('said so')!.pageSetup.fitToPage).toBe(false);
    // Assigning the same thing afterwards is a plain assignment, as it
    // is in ExcelJS: nothing is worked out.
    const plain = new Workbook().addWorksheet('S');
    plain.pageSetup = { fitToWidth: 1, fitToHeight: 0 };
    expect(plain.pageSetup.fitToPage).toBe(false);
  });

  it('leaves the sheet printing plainly when they are refused', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addWorksheet('S', { pageSetup: { scale: 1000 } }),
    ).toThrow();
    const ws = wb.getWorksheet('S')!;
    expect(ws.pageSetup.scale).toBe(100);
    expect(() =>
      wb.addWorksheet('T', {
        pageSetup: { orientation: 'landscape' },
        headerFooter: { oddHeader: 'x'.repeat(1_000_000) },
      }),
    ).toThrow();
    expect(wb.getWorksheet('T')!.pageSetup.orientation).toBe('portrait');
  });

  it('still refuses the options it does not carry', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addWorksheet('S', { paperSize: 9, orientation: 'x' } as never),
    ).toThrow(/`paperSize`, `orientation`/);
  });
});

describe('page breaks', () => {
  it('breaks the printed page where ExcelJS breaks it', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 12; row++) ws.getCell('A' + row).value = row;
    expect(ws.rowBreaks).toEqual([]);
    ws.getRow(4).addPageBreak();
    ws.getRow(8).addPageBreak();
    // Saying it twice is still the one break.
    ws.getRow(4).addPageBreak();
    expect(ws.rowBreaks).toEqual([
      { id: 4, max: 16383, man: 1 },
      { id: 8, max: 16383, man: 1 },
    ]);
    const xml = partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      SHEET,
    )!;
    // The same element ExcelJS writes, but for `max`: it writes 16838,
    // which is no column of Excel's (4.4.0, 2026-12-04).
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="2">' +
        '<brk id="4" max="16383" man="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    // ExcelJS loses them on the way back in; compat reads what is there.
    expect(back.getWorksheet('S')!.rowBreaks).toEqual([
      { id: 4, max: 16383, man: 1 },
      { id: 8, max: 16383, man: 1 },
    ]);
  });

  it('breaks the page over the columns it is told, as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 12; row++) ws.getCell('A' + row).value = row;
    // ExcelJS 4.4.0 writes `min="1" max="4"` for this (`doc/row.js`:
    // `Math.max(0, lft - 1) || 0`), measured 2026-12-04.
    ws.getRow(4).addPageBreak(2, 5);
    // A left of 1 is no column past the first, so it falls away; a
    // right of 1 does the same and the break reaches the whole sheet.
    ws.getRow(8).addPageBreak(1, 1);
    expect(ws.rowBreaks).toEqual([
      { id: 4, max: 4, man: 1, min: 1 },
      { id: 8, max: 16383, man: 1 },
    ]);
    const xml = partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      SHEET,
    )!;
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="2">' +
        '<brk id="4" min="1" max="4" man="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.rowBreaks).toEqual([
      { id: 4, max: 4, man: 1, min: 1 },
      { id: 8, max: 16383, man: 1 },
    ]);
  });

  it('adds a break to a file ExcelJS wrote, keeping what it says', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    const first = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    // The element ExcelJS 4.4.0 writes for
    // `getRow(3).addPageBreak(2, 5)` and `getRow(9).addPageBreak()`
    // (2026-12-04 measured): `max="16838"` is no column of Excel's.
    const patched = repack(first, {
      [SHEET]: (bytes) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(bytes)
            .replace(
              '</worksheet>',
              '<rowBreaks count="2" manualBreakCount="2">' +
                '<brk id="3" max="4" man="1" min="1"/>' +
                '<brk id="9" max="16838" man="1"/></rowBreaks></worksheet>',
            ),
        ),
    });
    const back = new Workbook();
    await back.xlsx.load(patched.slice().buffer as ArrayBuffer);
    const held = back.getWorksheet('S')!;
    expect(held.rowBreaks).toEqual([
      { id: 3, max: 4, man: 1, min: 1 },
      { id: 9, max: 16838, man: 1 },
    ]);
    held.getRow(11).addPageBreak();
    const xml = partOf(
      new Uint8Array((await back.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      SHEET,
    )!;
    // Both of ExcelJS's breaks stay exactly as they were written.
    expect(xml).toContain(
      '<rowBreaks count="3" manualBreakCount="3">' +
        '<brk id="3" max="4" man="1" min="1"/>' +
        '<brk id="9" max="16838" man="1"/>' +
        '<brk id="11" max="16383" man="1"/></rowBreaks>',
    );
  });

  it('edits the columns of a sheet ExcelJS broke into pages', async () => {
    // ExcelJS reaches a row break to `max="16838"`, past Excel's last
    // column (`16383`), and leaves it alone through `spliceColumns`
    // (4.4.0 measured, 2026-12-05). A reach past the edge still covers
    // every column, so the column edit has nothing to follow.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    const patched = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        [SHEET]: (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                '<rowBreaks count="1" manualBreakCount="1">' +
                  '<brk id="4" max="16838" man="1"/></rowBreaks></worksheet>',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(patched.slice().buffer as ArrayBuffer);
    const held = back.getWorksheet('S')!;
    held.spliceColumns(2, 0, []);
    expect(
      partOf(
        new Uint8Array(
          (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
        ),
        SHEET,
      )!,
    ).toContain(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" max="16838" man="1"/></rowBreaks>',
    );
  });

  it('refuses a push to `rowBreaks` rather than dropping it', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.getRow(4).addPageBreak();
    const breaks = ws.rowBreaks;
    // ExcelJS holds a plain array and writes it out at the end; here
    // the sheet is read afresh, so a change to the list would be lost.
    expect(() =>
      (breaks as unknown as { id: number }[]).push({ id: 8 }),
    ).toThrow(TypeError);
    expect(() => {
      (breaks[0] as { max: number }).max = 1;
    }).toThrow(TypeError);
    expect(ws.rowBreaks).toEqual([{ id: 4, max: 16383, man: 1 }]);
  });

  it('refuses more page breaks than Excel holds', () => {
    const ws = new Workbook().addWorksheet('S');
    // Set at once: adding one reads the ones before it again, and a busy
    // machine counting coverage took over 30 seconds to add them all.
    ws.core.rowPageBreaks = Array.from({ length: 1025 }, (_, at) => at + 1);
    ws.getRow(1026).addPageBreak();
    expect(ws.rowBreaks).toHaveLength(1026);
    expect(() => ws.getRow(1027).addPageBreak()).toThrow(
      /a sheet holds 1026 row page breaks, not 1027/,
    );
  });

  it('keeps what a break the file already holds says', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    const first = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const patched = repack(first, {
      [SHEET]: (bytes) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(bytes)
            .replace(
              '</worksheet>',
              '<rowBreaks count="1" manualBreakCount="0">' +
                '<!-- from the pivot --><brk id="4" min="1" max="4" pt="1"/>' +
                '</rowBreaks></worksheet>',
            ),
        ),
    });
    const back = new Workbook();
    await back.xlsx.load(patched.slice().buffer as ArrayBuffer);
    const held = back.getWorksheet('S')!;
    // Read as it stands, not as a manual break across the sheet.
    expect(held.rowBreaks).toEqual([{ id: 4, max: 4, man: 0, min: 1 }]);
    held.getRow(8).addPageBreak();
    const xml = partOf(
      new Uint8Array((await back.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      SHEET,
    )!;
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="1">' +
        '<!-- from the pivot --><brk id="4" min="1" max="4" pt="1"/>' +
        '<brk id="8" max="16383" man="1"/></rowBreaks>',
    );
  });
});
