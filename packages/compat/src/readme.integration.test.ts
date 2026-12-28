/**
 * The ExcelJS README's own examples, run against compat.
 *
 * The snippets in this file are from the ExcelJS README (ExcelJS 4.4.0,
 * MIT licence, Copyright (c) 2014-2019 Guyon Roche — see NOTICE), changed only
 * where this file says so. Every section of that README that compat
 * covers runs here; `apps/docs/migration.md` lists the sections still to come and what
 * compat does differently.
 *
 * The expected values were measured by running the same snippet through
 * ExcelJS 4.4.0 (2026-11-26).
 */
import type { Worksheet } from './worksheet';

import { PassThrough, Readable, Writable } from 'node:stream';
import { describe, expect, it } from 'vitest';

import ExcelJS from './index';

describe('README: Create a Workbook, Add a Worksheet', () => {
  it('runs as written', () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('My Sheet');
    expect(sheet.name).toBe('My Sheet');
  });

  it('runs the options the second parameter takes', () => {
    const workbook = new ExcelJS.Workbook();
    // create a sheet with red tab colour. The README writes `FFC0000`,
    // which is seven hex digits and so no colour at all: Excel reads the
    // last six of them (`FC0000`, 16.115.2 measured 2026-12-03) and
    // ExcelJS writes it out as it stands. compat refuses it the way it
    // refuses every other hex that is not six or eight digits, so the
    // colour here is the eight-digit one (apps/docs/migration.md).
    expect(() =>
      workbook.addWorksheet('Red', {
        properties: { tabColor: { argb: 'FFC0000' } },
      }),
    ).toThrow(/invalid color/);
    const sheet = workbook.addWorksheet('My Sheet', {
      properties: { tabColor: { argb: 'FFFC0000' } },
    });
    expect(sheet.properties.tabColor).toEqual({ argb: 'FFFC0000' });
  });
});

describe('README: Set Workbook Properties, Set Calculation Properties', () => {
  it('runs as written', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Me';
    workbook.lastModifiedBy = 'Her';
    workbook.created = new Date(1985, 8, 30);
    workbook.modified = new Date();
    workbook.lastPrinted = new Date(2016, 9, 27);

    // Set workbook dates to 1904 date system
    workbook.properties.date1904 = true;

    // Force workbook calculation on load
    workbook.calcProperties.fullCalcOnLoad = true;

    workbook.addWorksheet('S').getCell('A1').value = 1;
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(await workbook.xlsx.writeBuffer());
    expect(back.creator).toBe('Me');
    expect(back.lastModifiedBy).toBe('Her');
    expect(back.created).toEqual(new Date(1985, 8, 30));
    expect(back.lastPrinted).toEqual(new Date(2016, 9, 27));
    expect(back.properties.date1904).toBe(true);
    expect(back.calcProperties.fullCalcOnLoad).toBe(true);
  });
});

describe('README: Access Worksheets', () => {
  it('runs as written', () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('My Sheet');
    const names: string[] = [];
    workbook.eachSheet(function (worksheet) {
      names.push(worksheet.name);
    });
    expect(names).toEqual(['My Sheet']);
    expect(workbook.getWorksheet('My Sheet')?.name).toBe('My Sheet');
    expect(workbook.getWorksheet(1)?.name).toBe('My Sheet');
    expect(workbook.worksheets[0]?.name).toBe('My Sheet');
  });
});

describe('README: Columns', () => {
  it('runs the part compat covers', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.columns = [
      { header: 'Id', key: 'id', width: 10 },
      { header: 'Name', key: 'name', width: 32 },
      { header: 'D.O.B.', key: 'DOB', width: 10, outlineLevel: 1 },
    ];

    const idCol = worksheet.getColumn('id');
    const nameCol = worksheet.getColumn('B');
    const dobCol = worksheet.getColumn(3);
    expect([idCol.number, nameCol.number, dobCol.number]).toEqual([1, 2, 3]);

    // Note: will overwrite cell value C1
    dobCol.header = 'Date of Birth';
    expect(worksheet.getCell('C1').value).toBe('Date of Birth');

    // Note: this will overwrite cell values C1:C2
    dobCol.header = ['Date of Birth', 'A.K.A. D.O.B.'];
    expect(worksheet.getCell('C2').value).toBe('A.K.A. D.O.B.');

    // from this point on, this column will be indexed by 'dob' and not 'DOB'
    dobCol.key = 'dob';
    expect(worksheet.getColumnKey('DOB')).toBeUndefined();

    dobCol.width = 15;
    dobCol.hidden = true;
    expect([dobCol.width, dobCol.hidden]).toEqual([15, true]);

    worksheet.getColumn(4).outlineLevel = 0;
    worksheet.getColumn(5).outlineLevel = 1;
    expect(worksheet.getColumn(5).outlineLevel).toBe(1);

    const rows: number[] = [];
    dobCol.eachCell(function (_cell, rowNumber) {
      rows.push(rowNumber);
    });
    expect(rows).toEqual([1, 2]);

    // add a column of new values
    worksheet.getColumn(6).values = [1, 2, 3, 4, 5];
    expect(worksheet.getCell('F1').value).toBe(1);
    expect(worksheet.getCell('F5').value).toBe(5);
  });
});

describe('README: Rows, Add Rows', () => {
  it('runs the part compat covers', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.columns = [
      { header: 'Id', key: 'id' },
      { header: 'Name', key: 'name' },
      { header: 'D.O.B.', key: 'dob' },
    ];

    // Get a row object. If it doesn't already exist, a new empty one will be returned
    const row = worksheet.getRow(5);
    expect(row.number).toBe(5);
    const rows = worksheet.getRows(5, 2);
    expect(rows?.length).toBe(2);

    const sheet = new ExcelJS.Workbook().addWorksheet('S');
    sheet.columns = [
      { header: 'Id', key: 'id' },
      { header: 'Name', key: 'name' },
      { header: 'D.O.B.', key: 'dob' },
    ];
    sheet.addRow({ id: 1, name: 'John Doe', dob: new Date(1970, 1, 1) });
    sheet.addRow([3, 'Sam', new Date()]);

    // Add a row by sparse Array (assign to columns A, E & I)
    const rowValues: (number | string | Date)[] = [];
    rowValues[1] = 4;
    rowValues[5] = 'Kyle';
    rowValues[9] = new Date();
    sheet.addRow(rowValues);

    const added = sheet.addRows([
      [5, 'Bob', new Date()],
      { id: 6, name: 'Barbara', dob: new Date() },
    ]);
    expect(added.map((r) => r.number)).toEqual([5, 6]);
    expect(sheet.getCell('A2').value).toBe(1);
    expect(sheet.getCell('E4').value).toBe('Kyle');
    expect(sheet.getCell('B6').value).toBe('Barbara');
  });
});

describe('README: Handling Individual Cells', () => {
  it('runs the part compat covers', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    const cell = worksheet.getCell('C3');

    cell.value = new Date(1968, 5, 1);
    expect(cell.type).toEqual(ExcelJS.ValueType.Date);
    expect(cell.text).toBe(new Date(1968, 5, 1).toString());
  });
});

describe('README: Styles', () => {
  it('runs the part compat covers', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    // assign a style to a cell
    ws.getCell('A1').numFmt = '0.00%';

    // Apply styles to worksheet columns
    ws.columns = [
      { header: 'Id', key: 'id', width: 10 },
      {
        header: 'Name',
        key: 'name',
        width: 32,
        style: { font: { name: 'Arial Black' } },
      },
      {
        header: 'D.O.B.',
        key: 'DOB',
        width: 10,
        style: { numFmt: 'dd/mm/yyyy' },
      },
    ];

    // Set Column 3 to Currency Format
    ws.getColumn(3).numFmt = '"£"#,##0.00;[Red]\\-"£"#,##0.00';

    // Set Row 2 to Comic Sans.
    ws.getRow(2).font = {
      name: 'Comic Sans MS',
      family: 4,
      size: 16,
      underline: 'double',
      bold: true,
    };

    expect(ws.getCell('B1').font).toEqual({ name: 'Arial Black' });
    expect(ws.getColumn(3).numFmt).toBe('"£"#,##0.00;[Red]\\-"£"#,##0.00');
    expect(ws.getCell('A2').font?.name).toBe('Comic Sans MS');
  });

  it('runs the Number Formats example', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    // display value as '1 3/5'
    ws.getCell('A1').value = 1.6;
    ws.getCell('A1').numFmt = '# ?/?';

    // display value as '1.60%'
    ws.getCell('B1').value = 0.016;
    ws.getCell('B1').numFmt = '0.00%';

    expect([ws.getCell('A1').numFmt, ws.getCell('B1').numFmt]).toEqual([
      '# ?/?',
      '0.00%',
    ]);
  });
});

describe('README: Fills', () => {
  it('runs the Fills example whole', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    // fill A1 with red darkVertical stripes
    ws.getCell('A1').fill = {
      type: 'pattern',
      pattern: 'darkVertical',
      fgColor: { argb: 'FFFF0000' },
    };

    // fill A2 with yellow dark trellis and blue behind
    ws.getCell('A2').fill = {
      type: 'pattern',
      pattern: 'darkTrellis',
      fgColor: { argb: 'FFFFFF00' },
      bgColor: { argb: 'FF0000FF' },
    };

    // fill A3 with solid coral
    ws.getCell('A3').fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'F08080' },
    };

    // fill A4 with blue-white-blue gradient from left to right
    ws.getCell('A4').fill = {
      type: 'gradient',
      gradient: 'angle',
      degree: 0,
      stops: [
        { position: 0, color: { argb: 'FF0000FF' } },
        { position: 0.5, color: { argb: 'FFFFFFFF' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    };

    // fill A5 with red-green gradient from center
    ws.getCell('A5').fill = {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF00FF00' } },
      ],
    };

    expect(ws.getCell('A2').fill).toEqual({
      type: 'pattern',
      pattern: 'darkTrellis',
      fgColor: { argb: 'FFFFFF00' },
      bgColor: { argb: 'FF0000FF' },
    });
    expect(ws.getCell('A4').fill).toEqual({
      type: 'gradient',
      gradient: 'angle',
      degree: 0,
      stops: [
        { position: 0, color: { argb: 'FF0000FF' } },
        { position: 0.5, color: { argb: 'FFFFFFFF' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    });
    expect(ws.getCell('A5').fill).toEqual({
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF00FF00' } },
      ],
    });
  });
});

describe('README: Merged Cells', () => {
  it('runs the Merged Cells example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    const myFonts = { arial: { name: 'Arial', size: 12 } };
    // merge a range of cells
    worksheet.mergeCells('A4:B5');

    // ... merged cells are linked
    worksheet.getCell('B5').value = 'Hello, World!';
    expect(worksheet.getCell('B5').value).toBe(worksheet.getCell('A4').value);
    // The README compares the handles themselves; compat makes a new
    // handle on every lookup, so the address is what matches
    // (apps/docs/migration.md).
    expect(worksheet.getCell('B5').master.address).toBe(
      worksheet.getCell('A4').address,
    );

    // ... merged cells share the same style object
    expect(worksheet.getCell('B5').style).toEqual(
      worksheet.getCell('A4').style,
    );
    // The README writes through the object it just read; compat hands
    // formats back frozen, so the font is assigned instead, and it still
    // reaches every cell of the merge.
    worksheet.getCell('B5').font = myFonts.arial;
    expect(worksheet.getCell('A4').font).toEqual(myFonts.arial);

    // unmerging the cells breaks the style links
    worksheet.unMergeCells('A4');
    expect(worksheet.getCell('B5').style).not.toEqual(
      worksheet.getCell('A4').style,
    );
    expect(worksheet.getCell('B5').font).not.toEqual(myFonts.arial);

    // merge by top-left, bottom-right
    worksheet.mergeCells('K10', 'M12');

    // merge by start row, start column, end row, end column (equivalent to K10:M12)
    // The README's two lines name the same range, so the second is a
    // merge over a merge; ExcelJS throws here too ("Cannot merge already
    // merged cells", 4.4.0 measured, 2026-11-26), so it is shown on an
    // empty range instead.
    expect(() => worksheet.mergeCells(10, 11, 12, 13)).toThrow();
    worksheet.mergeCells(20, 11, 22, 13);
    expect(worksheet.core.merges).toEqual(['K10:M12', 'K20:M22']);
  });
});

describe('README: Data Validations', () => {
  it('runs the Data Validations example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    // Specify list of valid values (One, Two, Three, Four).
    // Excel will provide a dropdown with these values.
    worksheet.getCell('A1').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"One,Two,Three,Four"'],
    };

    // Specify list of valid values from a range.
    // Excel will provide a dropdown with these values.
    worksheet.getCell('A2').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['$D$5:$F$5'],
    };

    // Specify Cell must be a whole number that is not 5.
    // Show the user an appropriate error message if they get it wrong
    worksheet.getCell('A3').dataValidation = {
      type: 'whole',
      operator: 'notEqual',
      showErrorMessage: true,
      formulae: [5],
      errorStyle: 'error',
      errorTitle: 'Five',
      error: 'The value must not be Five',
    };

    // Specify Cell must be a decimal number between 1.5 and 7.
    // Add 'tooltip' to help guid the user
    worksheet.getCell('A4').dataValidation = {
      type: 'decimal',
      operator: 'between',
      allowBlank: true,
      showInputMessage: true,
      formulae: [1.5, 7],
      promptTitle: 'Decimal',
      prompt: 'The value must between 1.5 and 7',
    };

    // Specify Cell must be have a text length less than 15
    worksheet.getCell('A5').dataValidation = {
      type: 'textLength',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [15],
    };

    // Specify Cell must be have be a date before 1st Jan 2016
    worksheet.getCell('A6').dataValidation = {
      type: 'date',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [new Date(2016, 0, 1)],
    };

    expect(worksheet.getCell('A1').dataValidation?.formulae).toEqual([
      '"One,Two,Three,Four"',
    ]);
    expect(worksheet.getCell('A4').dataValidation?.formulae).toEqual([1.5, 7]);
    // ExcelJS writes `errorStyle: 'error'`, which the file has no room
    // for, so it comes back as the `stop` it means (apps/docs/migration.md).
    expect(worksheet.getCell('A3').dataValidation?.errorStyle).toBeUndefined();
    // The date goes in and comes out as the same moment.
    expect(worksheet.getCell('A6').dataValidation?.formulae).toEqual([
      new Date(2016, 0, 1),
    ]);
  });
});

describe('README: Worksheet Properties', () => {
  it('runs the Worksheet Properties example', async () => {
    const workbook = new ExcelJS.Workbook();
    // create new sheet with properties
    const worksheet = workbook.addWorksheet('sheet', {
      properties: { tabColor: { argb: 'FF00FF00' } },
    });

    // create a new sheet writer with properties
    const chunks: Buffer[] = [];
    const sink = new Writable({
      write(chunk: Buffer, _encoding, next) {
        chunks.push(chunk);
        next();
      },
    });
    const workbookWriter = new ExcelJS.stream.xlsx.WorkbookWriter({
      stream: sink,
    });
    const worksheetWriter = workbookWriter.addWorksheet('sheet', {
      properties: { outlineLevelCol: 1 },
    });

    // adjust properties afterwards (not supported by worksheet-writer)
    worksheet.properties.outlineLevelCol = 2;
    worksheet.properties.defaultRowHeight = 15;

    expect(worksheet.properties.tabColor).toEqual({ argb: 'FF00FF00' });
    expect(worksheet.properties.outlineLevelCol).toBe(2);
    expect(worksheet.properties.defaultRowHeight).toBe(15);
    expect(worksheetWriter.properties.outlineLevelCol).toBe(1);

    worksheetWriter.addRow([1]).commit();
    await worksheetWriter.commit();
    await workbookWriter.commit();
    expect(chunks.length).toBeGreaterThan(0);
  });
});

describe('README: Page Setup', () => {
  it('runs the Page Setup example', () => {
    const workbook = new ExcelJS.Workbook();
    // create new sheet with pageSetup settings for A4 - landscape
    const worksheet = workbook.addWorksheet('sheet', {
      pageSetup: { paperSize: 9, orientation: 'landscape' },
    });

    // the sheet writer belongs to `stream.xlsx`, which compat has not
    // taken up yet (apps/docs/migration.md).

    // adjust pageSetup settings afterwards
    worksheet.pageSetup.margins = {
      left: 0.7,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    };

    // Set Print Area for a sheet
    worksheet.pageSetup.printArea = 'A1:G20';

    // Set multiple Print Areas by separating print areas with '&&'
    worksheet.pageSetup.printArea = 'A1:G10&&A11:G20';

    // Repeat specific rows on every printed page
    worksheet.pageSetup.printTitlesRow = '1:3';

    // Repeat specific columns on every printed page
    worksheet.pageSetup.printTitlesColumn = 'A:C';

    expect(worksheet.pageSetup.orientation).toBe('landscape');
    expect(worksheet.pageSetup.paperSize).toBe(9);
    expect(worksheet.pageSetup.printArea).toBe('A1:G10&&A11:G20');
    expect(worksheet.pageSetup.printTitlesRow).toBe('1:3');
    expect(worksheet.pageSetup.printTitlesColumn).toBe('A:C');
  });
});

describe('README: Headers and Footers', () => {
  it('runs the Headers and Footers example', () => {
    const workbook = new ExcelJS.Workbook();
    // Create worksheets with headers and footers
    const worksheet = workbook.addWorksheet('sheet', {
      headerFooter: {
        firstHeader: 'Hello Exceljs',
        firstFooter: 'Hello World',
      },
    });

    // Set footer (default centered), result: "Page 2 of 16"
    worksheet.headerFooter.oddFooter = 'Page &P of &N';

    // Set the left footer to 18px and italicize. Result: "Page 2 of 16"
    worksheet.headerFooter.oddFooter = '&LPage &P of &N';

    // Set the middle header to gray Aril, the result: "52 exceljs"
    worksheet.headerFooter.oddHeader = '&C&KCCCCCC&"Aril"52 exceljs';

    // Set the left, center, and right text of the footer.
    worksheet.headerFooter.oddFooter = '&Lexceljs&C&F&RPage &P';

    // Add different header & footer for the first page
    worksheet.headerFooter.differentFirst = true;
    worksheet.headerFooter.firstHeader = 'Hello Exceljs';
    worksheet.headerFooter.firstFooter = 'Hello World';

    expect(worksheet.headerFooter.oddFooter).toBe('&Lexceljs&C&F&RPage &P');
    expect(worksheet.headerFooter.oddHeader).toBe(
      '&C&KCCCCCC&"Aril"52 exceljs',
    );
    expect(worksheet.headerFooter.firstHeader).toBe('Hello Exceljs');
    expect(worksheet.headerFooter.differentFirst).toBe(true);
  });
});

describe('README: Sheet Protection', () => {
  it('runs the Sheet Protection example', async () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    const options = { formatCells: true };
    await worksheet.protect('the-password', options);

    // Worksheet protection can also be removed:
    worksheet.unprotect();
    expect(worksheet.core.protection).toBeUndefined();
  });
});

describe('README: Worksheet Views', () => {
  it('runs the Frozen Views example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.views = [
      {
        state: 'frozen',
        xSplit: 2,
        ySplit: 3,
        topLeftCell: 'G10',
        activeCell: 'A1',
      },
    ];

    expect(worksheet.core.frozen).toEqual({ rows: 3, columns: 2 });
    expect(worksheet.views[0]).toMatchObject({
      state: 'frozen',
      xSplit: 2,
      ySplit: 3,
      topLeftCell: 'G10',
      activeCell: 'A1',
    });
  });

  it('runs the Split Views example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.views = [
      {
        state: 'split',
        xSplit: 2000,
        ySplit: 3000,
        topLeftCell: 'G10',
        activeCell: 'A1',
      },
    ];

    // Nothing is frozen by a plain split.
    expect(worksheet.core.frozen).toBeUndefined();
    expect(worksheet.views[0]).toMatchObject({
      state: 'split',
      xSplit: 2000,
      ySplit: 3000,
      activePane: 'topLeft',
    });
  });
});

describe('README: Auto filters', () => {
  it('runs the Auto filters example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.autoFilter = 'A1:C1';

    // Set an auto filter from A1 to C1
    worksheet.autoFilter = { from: 'A1', to: 'C1' };

    // Set an auto filter from the cell in row 3 and column 1
    // to the cell in row 5 and column 12
    worksheet.autoFilter = {
      from: { row: 3, column: 1 },
      to: { row: 5, column: 12 },
    };

    // Set an auto filter from D3 to the
    // cell in row 7 and column 5
    worksheet.autoFilter = { from: 'D3', to: { row: 7, column: 5 } };

    expect(worksheet.core.autoFilter).toBe('D3:E7');
  });
});

describe('README: Insert Rows', () => {
  it('runs the Insert Rows example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.columns = [
      { key: 'id' },
      { key: 'name' },
      { key: 'dob' },
    ] as never;

    // Insert a couple of Rows by key-value, shifting down rows every time
    worksheet.insertRow(1, {
      id: 1,
      name: 'John Doe',
      dob: new Date(1970, 1, 1),
    });
    worksheet.insertRow(1, {
      id: 2,
      name: 'Jane Doe',
      dob: new Date(1965, 1, 7),
    });

    // Insert a row by contiguous Array (assign to columns A, B & C)
    worksheet.insertRow(1, [3, 'Sam', new Date()]);

    // Insert a row by sparse Array (assign to columns A, E & I)
    const rowValues: unknown[] = [];
    rowValues[1] = 4;
    rowValues[5] = 'Kyle';
    rowValues[9] = new Date();
    // insert new row and return as row object
    const insertedRow = worksheet.insertRow(1, rowValues as never);

    // The `'i'` and `'o'` styles are not here yet (apps/docs/migration.md).

    // Insert an array of rows, in position 1, shifting down current
    // position 1 and later rows by 2 rows
    const rows = [
      [5, 'Bob', new Date()], // row by array
      { id: 6, name: 'Barbara', dob: new Date() },
    ];
    // insert new rows and return them as array of row objects
    const insertedRows = worksheet.insertRows(1, rows as never);

    // A row handle is a place in the sheet, not a row that moves with
    // the ones put in above it — the same in ExcelJS, whose rows carry
    // their own number too.
    expect(insertedRow.number).toBe(1);
    expect(insertedRows.map((row) => row.number)).toEqual([1, 2]);
    expect(worksheet.getCell('A1').value).toBe(5);
    expect(worksheet.getCell('A2').value).toBe(6);
    expect(worksheet.getCell('A3').value).toBe(4);
    expect(worksheet.getCell('E3').value).toBe('Kyle');
    expect(worksheet.getCell('A4').value).toBe(3);
    expect(worksheet.getCell('B6').value).toBe('John Doe');
  });
});

describe('README: Splice Columns', () => {
  it('runs the Splice Columns example', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    for (let r = 1; r <= 3; r++)
      for (let c = 1; c <= 5; c++)
        worksheet.getCell(r, c).value = `${String.fromCharCode(64 + c)}${r}`;
    const newCol3Values = ['n1', 'n2', 'n3'];
    const newCol4Values = ['m1', 'm2', 'm3'];

    // remove one column and insert two more.
    // Note: columns 4 and above will be shifted right by 1 column.
    worksheet.spliceColumns(3, 1, newCol3Values, newCol4Values);

    expect(
      [1, 2, 3, 4, 5, 6].map((c) => worksheet.getCell(1, c).value),
    ).toEqual(['A1', 'B1', 'n1', 'm1', 'D1', 'E1']);
    expect(worksheet.getCell(3, 4).value).toBe('m3');
  });
});

describe('README: Shared Formula', () => {
  it('runs the master with its range, and the cells that share it', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    worksheet.getCell('A2').value = {
      formula: 'A1',
      result: 10,
      shareType: 'shared',
      ref: 'A2:B3',
    };
    worksheet.getCell('B2').value = { sharedFormula: 'A2', result: 10 };
    // The README's own line: the formula getter translates the master's
    // text to what it reads where the cell is.
    expect(worksheet.getCell('B2').formula).toBe('B1');
    expect(worksheet.getCell('B2').value).toEqual({
      sharedFormula: 'A2',
      result: 10,
    });
    // ExcelJS writes the master alone and leaves the cells its `ref`
    // names empty (4.4.0 measured, 2026-12-11); compat writes the group
    // the `ref` names, so A3 and B3 read the master too.
    expect(worksheet.getCell('B3').value).toEqual({ sharedFormula: 'A2' });
    expect(worksheet.getCell('B3').formula).toBe('B2');
  });

  it('runs the fill as written, with a list and with a function', async () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    // set A1 to starting number
    worksheet.getCell('A1').value = 1;

    // fill A2 to A10 with ascending count starting from A1
    worksheet.fillFormula('A2:A10', 'A1+1', [2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(worksheet.getCell('A2').value).toEqual({
      formula: 'A1+1',
      result: 2,
    });
    expect(worksheet.getCell('A10').value).toEqual({
      sharedFormula: 'A2',
      result: 10,
    });
    expect(worksheet.getCell('A10').formula).toBe('A9+1');

    const other = new ExcelJS.Workbook().addWorksheet('S');
    // fill A2 to A100 with ascending count starting from A1
    other.fillFormula('A2:A100', 'A1+1', (row) => row);
    expect(other.getCell('A100').value).toEqual({
      sharedFormula: 'A2',
      result: 100,
    });

    // fill A2:B3 with array formula "A1"
    const filled = new ExcelJS.Workbook().addWorksheet('S');
    filled.fillFormula('A2:B3', 'A1', [1, 1, 1, 1], 'array');
    expect(filled.getCell('A2').value).toEqual({
      formula: 'A1',
      shareType: 'array',
      ref: 'A2:B3',
      result: 1,
    });
    // The file says it as Excel's own fill does.
    const wb = new ExcelJS.Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.fillFormula('B1:B3', 'A1*2', [2, 4, 6]);
    const bytes = await wb.xlsx.writeBuffer();
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(bytes);
    const read = back.getWorksheet('S')!;
    expect(read.getCell('B1').value).toEqual({ formula: 'A1*2', result: 2 });
    expect(read.getCell('B3').value).toEqual({
      sharedFormula: 'B1',
      result: 6,
    });
  });
});

describe('README: Cell Comments', () => {
  it('runs the plain text note as written', () => {
    const worksheet = new ExcelJS.Workbook().addWorksheet('S');
    // plain text note
    worksheet.getCell('A1').note = 'Hello, ExcelJS!';
    expect(worksheet.getCell('A1').note).toBe('Hello, ExcelJS!');
  });

  it('runs the colourful note and the box it draws', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    // The README's runs, as written, and the `margins`, `protection` and
    // `editAs` the snippet goes on to set. The README writes the last
    // two's values as the bare words `True` and `False`, which are no
    // JavaScript; ExcelJS reads them as the strings the file holds, so
    // they are strings below.
    const texts = [
      {
        font: {
          size: 12,
          color: { theme: 0 },
          name: 'Calibri',
          family: 2,
          scheme: 'minor' as const,
        },
        text: 'This is ',
      },
      {
        font: {
          italic: true,
          size: 12,
          color: { theme: 0 },
          name: 'Calibri',
          scheme: 'minor' as const,
        },
        text: 'a',
      },
      {
        font: {
          size: 12,
          color: { theme: 1 },
          name: 'Calibri',
          family: 2,
          scheme: 'minor' as const,
        },
        text: ' ',
      },
      {
        font: {
          size: 12,
          color: { argb: 'FFFF6600' },
          name: 'Calibri',
          scheme: 'minor' as const,
        },
        text: 'colorful',
      },
      {
        font: {
          size: 12,
          color: { theme: 1 },
          name: 'Calibri',
          family: 2,
          scheme: 'minor' as const,
        },
        text: ' text ',
      },
      {
        font: {
          size: 12,
          color: { argb: 'FFCCFFCC' },
          name: 'Calibri',
          scheme: 'minor' as const,
        },
        text: 'with',
      },
      {
        font: {
          size: 12,
          color: { theme: 1 },
          name: 'Calibri',
          family: 2,
          scheme: 'minor' as const,
        },
        text: ' in-cell ',
      },
      {
        font: {
          bold: true,
          size: 12,
          color: { theme: 1 },
          name: 'Calibri',
          family: 2,
          scheme: 'minor' as const,
        },
        text: 'format',
      },
    ];
    const box = {
      margins: {
        insetmode: 'custom' as const,
        inset: [0.25, 0.25, 0.35, 0.35],
      },
      protection: { locked: 'True', lockText: 'False' },
      editAs: 'twoCells' as const,
    };
    ws.getCell('B1').note = { texts, ...box };
    expect(ws.getCell('B1').note).toEqual({ texts, ...box });
  });

  it('refuses the Cell Comments Margins snippet rather than ignore it', () => {
    // README: `ws.getCell('B1').note.margins = {insetmode: 'custom', …}`.
    // ExcelJS hands back the note it holds, so that reaches the file
    // there (measured 4.4.0, 2026-11-27). compat gives a copy, frozen, so
    // this says so instead of doing nothing (apps/docs/migration.md).
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    ws.getCell('B1').note = { texts: [{ font: { bold: true }, text: 'x' }] };
    expect(() => {
      (ws.getCell('B1').note as { margins?: unknown }).margins = {
        insetmode: 'custom',
        inset: [0.25, 0.25, 0.35, 0.35],
      };
    }).toThrow(TypeError);
  });
});

describe('README: File I/O — CSV', () => {
  it('reads a csv from a stream, as the README does', async () => {
    // README: `const worksheet = await workbook.csv.read(stream);`.
    // `readFile` is left out: compat does not reach for Node
    // (apps/docs/migration.md), and `read` takes the text or the bytes too.
    const workbook = new ExcelJS.Workbook();
    const stream = Readable.from(['id,name\n1,Ada\n']);
    const worksheet = await workbook.csv.read(stream);
    expect(worksheet.getRow(2).values).toEqual([undefined, 1, 'Ada']);
  });

  it('writes a csv of one named sheet, as the README does', async () => {
    // README: `await workbook.csv.write(stream, {sheetName: 'Page name'})`,
    // here through `writeBuffer`.
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Page name').addRow(['a', 1]);
    const bytes = await workbook.csv.writeBuffer({ sheetName: 'Page name' });
    expect(new TextDecoder('utf-8', { ignoreBOM: false }).decode(bytes)).toBe(
      'a,1\r\n',
    );
  });

  it('writes a csv to a stream, as the README does', async () => {
    const chunks: Buffer[] = [];
    const stream = new Writable({
      write(chunk: Buffer, _encoding, next) {
        chunks.push(chunk);
        next();
      },
    });
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Page name').addRow(['a', 1]);
    await workbook.csv.write(stream, { sheetName: 'Page name' });
    expect(new TextDecoder().decode(Buffer.concat(chunks))).toBe('a,1\r\n');
  });

  it('reads and writes an xlsx by streams, as the README does', async () => {
    // README: `await workbook.xlsx.write(stream)` and
    // `await workbook.xlsx.read(stream)`.
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('S').addRow(['a', 1]);
    const stream = new PassThrough();
    const read = new ExcelJS.Workbook().xlsx.read(stream);
    await workbook.xlsx.write(stream);
    expect((await read).getWorksheet('S')!.getRow(1).values).toEqual([
      undefined,
      'a',
      1,
    ]);
  });

  it('reads European dates, as the README does', async () => {
    const workbook = new ExcelJS.Workbook();
    const options = { dateFormats: ['DD/MM/YYYY'] };
    const worksheet = await workbook.csv.read('27/11/2026,x\n', options);
    expect(worksheet.getCell('A1').value).toEqual(
      new Date(Date.UTC(2026, 10, 27)),
    );
    expect(worksheet.getCell('B1').value).toBe('x');
  });

  it('reads with custom value parsing, as the README does', async () => {
    const workbook = new ExcelJS.Workbook();
    const options = {
      map(value: string, index: number) {
        switch (index) {
          case 0:
            return value;
          case 1:
            return new Date(value);
          case 2:
            return JSON.parse(value) as unknown;
          default:
            return parseFloat(value);
        }
      },
      parserOptions: { delimiter: '\t', quote: false },
    };
    const worksheet = await workbook.csv.read(
      '007\t2026-11-27\t{"formula":"1+1","result":2}\t2.50\n',
      options,
    );
    expect(worksheet.getRow(1).values).toEqual([
      undefined,
      '007',
      new Date(Date.UTC(2026, 10, 27)),
      { formula: '1+1', result: 2 },
      2.5,
    ]);
  });

  it('writes with custom value formatting, as the README does', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook
      .addWorksheet('S')
      .addRow([
        'a',
        new Date(Date.UTC(2026, 10, 27)),
        { formula: '1+1', result: 2 },
        3,
      ]);
    const bytes = await workbook.csv.writeBuffer({
      map(value: unknown, index: number) {
        switch (index) {
          case 1:
            return (value as Date).toISOString().slice(0, 10);
          case 2:
            return (value as { result: number }).result;
          default:
            return value;
        }
      },
      formatterOptions: { delimiter: '\t', quote: false },
    });
    expect(new TextDecoder().decode(bytes)).toBe('a\t2026-11-27\t2\t3\r\n');
    const dated = await workbook.csv.writeBuffer({
      dateFormat: 'DD/MM/YYYY HH:mm:ss',
      dateUTC: true,
    });
    expect(new TextDecoder().decode(dated)).toBe(
      'a,27/11/2026 00:00:00,2,3\r\n',
    );
  });
});

describe('README: File I/O — XLSX', () => {
  it('writes and loads a buffer', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('S').getCell('A1').value = 'hello';
    // ExcelJS gives a Node Buffer here; compat gives a Uint8Array
    // (apps/docs/migration.md).
    const buffer = await workbook.xlsx.writeBuffer();

    const read = new ExcelJS.Workbook();
    await read.xlsx.load(buffer);
    expect(read.getWorksheet('S')?.getCell('A1').value).toBe('hello');
  });
});

describe('README: Streaming I/O — Streaming XLSX Writer', () => {
  it('runs the streaming example the README writes', async () => {
    // The README's options name a file; compat is given a stream
    // instead, since it does not reach for Node (apps/docs/migration.md).
    const chunks: Uint8Array[] = [];
    const options = {
      stream: {
        write(chunk: Uint8Array) {
          chunks.push(chunk);
          return true;
        },
        end() {},
      },
      useStyles: true,
      useSharedStrings: true,
    };
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter(options);
    const worksheet = workbook.addWorksheet('S');
    // The keys the rows below are written by, from the README's Columns
    // section: a row given an object is written by them.
    worksheet.columns = [
      { header: 'Id', key: 'id' },
      { header: 'Name', key: 'name' },
      { header: 'Etc', key: 'etc' },
    ];

    for (let i = 1; i <= 3; i++)
      worksheet
        .addRow({ id: i, name: `name ${i}`, etc: 'some other detail' })
        .commit();

    worksheet.mergeCells('A5:B6');
    worksheet.getCell('A5').value = 'I am merged';
    worksheet.getCell('C5').value = 'I am not';
    worksheet.getCell('C6').value = 'Neither am I';
    worksheet.getRow(6).commit(); // now rows 5 and 6 are committed.

    // Finished adding data. Commit the worksheet
    worksheet.commit();
    await workbook.commit();

    const bytes = new Uint8Array(
      chunks.reduce<number[]>((all, one) => [...all, ...one], []),
    );
    const read = new ExcelJS.Workbook();
    await read.xlsx.load(bytes);
    const back = read.getWorksheet('S')!;
    expect(back.getCell('A5').value).toBe('I am merged');
    expect(back.getCell('C6').value).toBe('Neither am I');
    expect(back.getRow(1).values).toEqual([undefined, 'Id', 'Name', 'Etc']);
    expect(back.getRow(4).values).toEqual([
      undefined,
      3,
      'name 3',
      'some other detail',
    ]);
  });
});

describe('README: Streaming I/O — Streaming XLSX Reader', () => {
  it('reads a workbook the way the README reads one', async () => {
    const made = new ExcelJS.Workbook();
    const sheet = made.addWorksheet('S');
    sheet.addRow(['a', 1]);
    sheet.addRow(['b', 2]);
    // The README reads a file by name; compat is given the bytes
    // instead, since it does not reach for Node (apps/docs/migration.md).
    const file = await made.xlsx.writeBuffer();

    const workbookReader = new ExcelJS.stream.xlsx.WorkbookReader(file);
    const seen: unknown[][] = [];
    for await (const worksheetReader of workbookReader) {
      for await (const row of worksheetReader) {
        seen.push(row.values as unknown[]);
      }
    }
    expect(seen).toEqual([
      [undefined, 'a', 1],
      [undefined, 'b', 2],
    ]);
  });
});

describe('README: Tables', () => {
  it('runs the table the README adds, as written', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    // add a table to a sheet
    ws.addTable({
      name: 'MyTable',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      style: {
        theme: 'TableStyleDark3',
        showRowStripes: true,
      },
      columns: [
        { name: 'Date', totalsRowLabel: 'Totals:', filterButton: true },
        { name: 'Amount', totalsRowFunction: 'sum', filterButton: false },
      ],
      rows: [
        [new Date('2019-07-20'), 70.1],
        [new Date('2019-07-21'), 70.6],
        [new Date('2019-07-22'), 70.1],
      ],
    });
    expect(ws.getRow(1).values).toEqual([undefined, 'Date', 'Amount']);
    expect(ws.getCell('B2').value).toBe(70.1);
    expect(ws.getCell('A5').value).toBe('Totals:');
    expect(ws.getCell('B5').value).toEqual({
      formula: 'SUBTOTAL(109,MyTable[Amount])',
    });
    const table = ws.getTable('MyTable')!;
    expect(table.tableRef).toBe('A1:B5');
    // The snippet gives `Date` a filter button and `Amount` none, and
    // each column says for itself, as ExcelJS writes them.
    expect(table.getColumn(0).filterButton).toBe(true);
    expect(table.getColumn(1).filterButton).toBe(false);
  });

  it('says what the README’s own table changes would need', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    ws.addTable({
      name: 'MyTable',
      ref: 'A1',
      columns: [{ name: 'Date' }, { name: 'Amount' }],
      rows: [[new Date('2019-07-20'), 70.1]],
    });
    // Every snippet under "Modifying Tables" ends in `table.commit()`,
    // which writes the change to the sheet. compat's commit carries
    // changed rows only (apps/docs/migration.md), so the rest say so where
    // they are written — at `tsc` as well as when they run.
    let table = ws.getTable('MyTable')!;
    const loose = table as unknown as Record<string, unknown>;
    // table top-left move to D4. Turning the header row and the totals
    // row on and off does carry now (apps/docs/migration.md).
    expect(() => {
      loose['ref'] = 'D4';
    }).toThrow(
      /`commit\(\)` carries rows, columns added or taken away, names, what a column puts in the totals row, whether there is one, whether there is a header row, which columns draw a filter button and how the table is drawn/,
    );
    // The README turns the header row on, which this table already has.
    table.headerRow = true;
    table.commit();
    expect(table.headerRow).toBe(true);
    // remove a column / insert one: these do carry now, through the
    // core's own Insert and Delete. The README's new column also names a
    // totals function, a totals formula, a totals result and a filter
    // button, and a column going in cannot take those (apps/docs/migration.md).
    // A removal goes in a commit of its own: the core cannot put a
    // column back as it was (apps/docs/migration.md).
    table.removeColumns(1, 1);
    table.commit();
    table = ws.getTable('MyTable')!;
    const letter = {
      name: 'Letter',
      totalsRowFunction: 'custom',
      totalsRowFormula: 'ROW()',
      filterButton: true,
    } as never;
    // The README's own index is 2, which is past the end of the one
    // column it has left; ExcelJS puts such a column at the end, and
    // compat says so, as `addRow` does for a row (apps/docs/migration.md).
    expect(() => table.addColumn(letter, ['a', 'b', 'c', 'd'], 2)).toThrow(
      /index must be a whole number from 0 to 1, not 2/,
    );
    expect(() => table.addColumn(letter, ['a', 'b', 'c', 'd'], 1)).toThrow(
      /cannot give a column added to a table its `filterButton`/,
    );
    table.addColumn({ name: 'Letter' }, ['a'], 1);
    table.commit();
    expect(ws.getRow(1).values).toEqual([undefined, 'Date', 'Letter']);
    expect(ws.getRow(2).values[2]).toBe('a');
    // Change Column Properties: the README's own line is the name, which
    // `commit()` now carries through the core's rename.
    table.getColumn(1).name = 'Code';
    table.commit();
    expect(ws.getRow(1).values).toEqual([undefined, 'Date', 'Code']);
    const loose2 = table.getColumn(1) as unknown as Record<string, unknown>;
    // The README's `filterButton` line carries now: this table has no
    // filter, so the commit gives it one and the column draws a button.
    expect(loose2['filterButton']).toBe(false);
    table.getColumn(1).filterButton = true;
    table.commit();
    expect(table.getColumn(1).filterButton).toBe(true);
    expect(table.getColumn(0).filterButton).toBe(false);
    // The other two have nowhere to read from, and say so when written.
    for (const name of ['style', 'totalsRowResult']) {
      expect(loose2[name]).toBeUndefined();
      expect(() => {
        loose2[name] = 'x';
      }).toThrow(
        new RegExp(
          `@xcelljs/compat cannot change \`${name}\` on a table column`,
        ),
      );
    }
    // The totals lines carry now, through the core: this table has no
    // totals row, so the commit says where they would go
    // (apps/docs/migration.md).
    const column = table.getColumn(1);
    column.totalsRowLabel = 'Totals';
    expect(() => table.commit()).toThrow(/has no totals row/);
    // On a table that has one they go in, cell and table part together.
    const sheet = new ExcelJS.Workbook().addWorksheet('S');
    sheet.addTable({
      name: 'Totalled',
      ref: 'A1',
      totalsRow: true,
      columns: [{ name: 'Date' }, { name: 'Amount' }],
      rows: [[new Date('2019-07-20'), 70.1]],
    });
    const totalled = sheet.getTable('Totalled')!;
    const second = totalled.getColumn(1);
    second.totalsRowLabel = 'Totals';
    second.totalsRowFunction = 'custom';
    second.totalsRowFormula = 'ROW()';
    totalled.commit();
    expect(sheet.getCell('B3').value).toEqual({
      formula: 'ROW()',
      result: undefined,
    });
  });

  it('runs the README’s own row changes, as written', () => {
    const ws = new ExcelJS.Workbook().addWorksheet('S');
    ws.addTable({
      name: 'MyTable',
      ref: 'A1',
      columns: [{ name: 'Date' }, { name: 'Amount' }, { name: 'Letter' }],
      rows: Array.from({ length: 8 }, (_, i) => [
        new Date(Date.UTC(2019, 6, 20 + i)),
        70 + i,
        'x',
      ]),
    });
    const table = ws.getTable('MyTable')!;
    // remove first two rows
    table.removeRows(0, 2);
    // insert new rows at index 5
    table.addRow([new Date('2019-08-05'), 5, 'Mid'], 5);
    // append new row to bottom of table
    table.addRow([new Date('2019-08-10'), 10, 'End']);
    // commit the table changes into the sheet
    table.commit();
    expect(table.height).toBe(8);
    expect(table.tableRef).toBe('A1:C9');
    expect(ws.getCell('C7').value).toBe('Mid');
    expect(ws.getCell('C9').value).toBe('End');
  });
});

describe('README: Conditional Formatting', () => {
  it('runs the checkerboard example as written', async () => {
    const wb = new ExcelJS.Workbook();
    const worksheet = wb.addWorksheet('S');
    // add a checkerboard pattern to A1:E7 based on row + col being even or odd
    worksheet.addConditionalFormatting({
      ref: 'A1:E7',
      rules: [
        {
          type: 'expression',
          formulae: ['MOD(ROW()+COLUMN(),2)=0'],
          style: {
            fill: {
              type: 'pattern',
              pattern: 'solid',
              bgColor: { argb: 'FF00FF00' },
            },
          },
        },
      ],
    });
    expect(worksheet.conditionalFormattings).toEqual([
      {
        ref: 'A1:E7',
        rules: [
          {
            type: 'expression',
            priority: 1,
            formulae: ['MOD(ROW()+COLUMN(),2)=0'],
            style: {
              fill: {
                type: 'pattern',
                pattern: 'solid',
                bgColor: { argb: 'FF00FF00' },
              },
            },
          },
        ],
      },
    ]);
    // It reaches the file too, where Excel reads it.
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.conditionalFormattings[0]!.ref).toBe(
      'A1:E7',
    );
  });

  it('writes the last rule kind of the README too', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    // The README's table of rule types ends with `timePeriod`.
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'timePeriod',
          timePeriod: 'lastWeek',
          style: { font: { bold: true } },
        },
      ],
    });
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const [rule] = back.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    expect([rule!.type, rule!['timePeriod']]).toEqual([
      'timePeriod',
      'lastWeek',
    ]);
  });
});

describe('README: Images', () => {
  /** The README's `fs.readFileSync('path/to.image.png')`, inline. */
  const buffer = new Uint8Array([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48,
    0x44, 0x52, 0, 0, 0, 0x64, 0, 0, 0, 0x32, 8, 6, 0, 0, 0, 0x1f, 0x3f, 0x0e,
    0xc5, 0, 0, 0, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x60, 0, 0,
    0, 2, 0, 1, 0xff, 0xff, 0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42,
    0x60, 0x82,
  ]);

  it('runs the Images examples as written', () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    worksheet.getCell('A1').value = 1;
    // add image to workbook by buffer
    const imageId2 = workbook.addImage({ buffer, extension: 'png' });
    // add image to workbook by base64
    const myBase64Image = `data:image/png;base64,${btoa(
      String.fromCharCode(...buffer),
    )}`;
    const imageId3 = workbook.addImage({
      base64: myBase64Image,
      extension: 'png',
    });
    expect([imageId2, imageId3]).toEqual([0, 1]);

    // insert an image over B2:D6
    worksheet.addImage(imageId2, 'B2:D6');
    // insert an image over part of B2:D6
    worksheet.addImage(imageId2, {
      tl: { col: 1.5, row: 1.5 },
      br: { col: 3.5, row: 5.5 },
    });
    worksheet.addImage(imageId2, {
      tl: { col: 0.1125, row: 0.4 },
      br: { col: 2.101046875, row: 3.4 },
      editAs: 'oneCell',
    });
    // add an image to a cell, sized in pixels at 96dpi
    worksheet.addImage(imageId3, {
      tl: { col: 0, row: 0 },
      ext: { width: 500, height: 200 },
    });
    expect(worksheet.getImages().map((image) => image.imageId)).toEqual([
      0, 0, 0, 1,
    ]);
    expect(worksheet.getImages()[1]!.range.tl).toMatchObject({
      nativeCol: 1,
      nativeColOff: 320_000,
    });
  });

  it('runs the background and hyperlink snippets, and names what is left', () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('S');
    // The README reads an image by filename; compat has no file system
    // under it.
    expect(() =>
      workbook.addImage({ filename: 'path/to/image.jpg', extension: 'jpeg' }),
    ).toThrow(/does not support `filename`/);
    const id = workbook.addImage({ buffer, extension: 'png' });
    // "set background"
    worksheet.addBackgroundImage(id);
    expect(worksheet.getBackgroundImageId()).toBe(id);
    // "add image with hyperlinks"
    worksheet.addImage(id, {
      tl: { col: 0, row: 0 },
      ext: { width: 500, height: 200 },
      hyperlinks: {
        hyperlink: 'http://www.somewhere.com',
        tooltip: 'http://www.somewhere.com',
      },
    });
    expect(worksheet.getImages()[0]!.range.hyperlinks).toEqual({
      hyperlink: 'http://www.somewhere.com',
      tooltip: 'http://www.somewhere.com',
    });
  });
});

describe('README: Duplicate a Row', () => {
  it('runs the duplicate example as written', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('duplicateTest');
    ws.getCell('A1').value = 'One';
    ws.getCell('A2').value = 'Two';
    ws.getCell('A3').value = 'Three';
    ws.getCell('A4').value = 'Four';

    // This line will duplicate the row 'One' twice but it will replace
    // rows 'Two' and 'Three'
    ws.duplicateRow(1, 2, false);
    expect([1, 2, 3, 4].map((r) => ws.getCell(`A${r}`).value)).toEqual([
      'One',
      'One',
      'One',
      'Four',
    ]);
  });

  it('inserts instead where the third parameter says so', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    for (const [r, value] of ['One', 'Two', 'Three'].entries())
      ws.getCell(`A${r + 1}`).value = value;
    ws.duplicateRow(1, 2, true);
    expect([1, 2, 3, 4, 5].map((r) => ws.getCell(`A${r}`).value)).toEqual([
      'One',
      'One',
      'One',
      'Two',
      'Three',
    ]);
  });
});

describe('README: Rows — row.splice', () => {
  const row = (ws: Worksheet) =>
    ['A', 'B', 'C', 'D', 'E', 'F'].map((c) => ws.getCell(`${c}1`).value);

  it('cuts cells and shifts the ones to the right left', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    for (const [i, c] of ['A', 'B', 'C', 'D', 'E'].entries())
      ws.getCell(`${c}1`).value = i + 1;
    // Cut one or more cells (cells to the right are shifted left)
    // Note: this operation will not affect other rows
    ws.getRow(1).splice(3, 2);
    expect(row(ws)).toEqual([1, 2, 5, null, null, null]);
  });

  it('removes one cell and inserts two more', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    for (const [i, c] of ['A', 'B', 'C', 'D', 'E'].entries())
      ws.getCell(`${c}1`).value = i + 1;
    // remove one cell and insert two more (cells to the right of the cut
    // cell will be shifted right)
    ws.getRow(1).splice(4, 1, 'new value 1', 'new value 2');
    expect(row(ws)).toEqual([1, 2, 3, 'new value 1', 'new value 2', 5]);
  });
});
