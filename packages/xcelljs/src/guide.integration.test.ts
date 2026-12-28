/**
 * The examples of the documentation site. `apps/docs/guide/*.md` takes each
 * `#region` below as it stands, so what a reader copies has been typed and
 * run here. `create`, `read` and `check` on the site come from
 * `llms.integration.test.ts`.
 */
import { describe, expect, it, vi } from 'vitest';

import {
  CsvWriter,
  Workbook,
  WorkbookReader,
  WorkbookWriter,
  WriteError,
  XcellError,
  inspect,
  readCsvStream,
  validate,
} from './index';

const png = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  ),
  (c) => c.charCodeAt(0),
);

async function reread(wb: Workbook): Promise<Workbook> {
  const bytes = await wb.write();
  expect(await validate(bytes)).toEqual([]);
  return Workbook.read(bytes);
}

/** `Data`: a header and rows 2 to 10, and `Report` reading it. */
function data(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  ws.cell('A1').value = 'Item';
  ws.cell('B1').value = 'Qty';
  for (let r = 2; r <= 10; r++) {
    ws.cell(r, 1).value = `Item ${r}`;
    ws.cell(r, 2).value = r;
  }
  wb.addSheet('Report').cell('A1').formula = 'SUM(Data!B2:B10)';
  return wb;
}

describe('the examples on the documentation site', () => {
  it('edit a file', async () => {
    const bytes = await data().write();
    // #region edit
    const wb = await Workbook.read(bytes); // or a Blob, a File, a stream
    const ws = wb.sheet('Data');
    if (!ws) throw new Error('no sheet called Data');
    ws.cell('B2').value = 120;
    const edited = await wb.write();
    // #endregion edit
    const back = await Workbook.read(edited);
    expect(back.sheet('Data')!.cell('B2').text).toBe('120');
  });

  it('set values and styles', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    // #region values
    ws.cell('A1').value = 'Pen';
    ws.cell('A2').value = 3;
    ws.cell('A3').value = true;
    ws.cell('A4').value = null; // empty again
    ws.cell('A5').formula = 'SUM(A2, 4)';
    ws.cell('A6').setDate(new Date(), 'local'); // or 'utc'
    // #endregion values
    // #region styles
    ws.cell('B1').style = { font: { bold: true } };
    ws.cell('B1').style = { font: { color: { rgb: 'FFC00000' } } }; // still bold
    ws.cell('B2').style = {
      numberFormat: '#,##0.00',
      fill: {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { rgb: 'FFFFF2CC' },
      },
      border: { bottom: { style: 'thin' } },
      alignment: { horizontal: 'right' },
    };
    ws.column('C').style = { numberFormat: 'yyyy-mm-dd' }; // new cells in C
    ws.column('C').width = 14;
    ws.row(1).height = 24;
    // #endregion styles
    const back = (await reread(wb)).sheet('S')!;
    expect(back.cell('A3').value).toEqual({ kind: 'boolean', value: true });
    expect(back.cell('A4').value).toEqual({ kind: 'empty' });
    expect(back.cell('A5').formula).toBe('SUM(A2, 4)');
    expect(back.cell('A6').value.kind).toBe('date');
    expect(back.cell('B1').style.font).toMatchObject({
      bold: true,
      color: { rgb: 'FFC00000' },
    });
    expect(back.cell('B2').style.numberFormat).toBe('#,##0.00');
    expect(back.cell('B2').style.alignment!.horizontal).toBe('right');
    expect(back.column('C').width).toBe(14);
  });

  it('put things on a sheet', async () => {
    const wb = data();
    const ws = wb.sheet('Data')!;
    const logo = png;
    // #region tables
    ws.addTable({ name: 'Sales', ref: 'A1:B10' }); // names from row 1
    ws.renameTable('Sales', 'Orders'); // formulas naming it follow
    ws.resizeTable('Orders', 'A1:C12');
    // #endregion tables
    // #region rules
    ws.addDataValidation('D2:D100', { type: 'list', values: ['Yes', 'No'] });
    ws.addConditionalFormat('B2:B100', {
      type: 'cellIs',
      operator: 'greaterThan',
      formula1: 100,
      style: { font: { bold: true } },
    });
    // #endregion rules
    // #region extras
    ws.cell('A1').note = { text: 'Checked', author: 'Kim' };
    ws.cell('A2').hyperlink = 'https://example.com';
    ws.addImage({ data: logo, at: 'F2', width: 120 }); // or at: 'F2:H8'
    ws.merge('F1:H1');
    ws.frozen = { rows: 1 };
    // #endregion extras
    // #region print
    ws.setPageSetup({
      orientation: 'landscape',
      fitToPage: true,
      printArea: 'A1:H40',
      printTitles: { rows: '1' },
    });
    ws.setHeaderFooter({ oddFooter: '&CPage &P of &N' });
    ws.protect({ sort: true }); // still allows sorting; password is optional
    // #endregion print
    const back = (await reread(wb)).sheet('Data')!;
    expect(back.tables[0]).toMatchObject({ name: 'Orders', ref: 'A1:C12' });
    expect(back.dataValidations).toHaveLength(1);
    expect(back.conditionalFormats).toHaveLength(1);
    expect(back.cell('A1').note!.text).toBe('Checked');
    expect(back.images).toHaveLength(1);
    expect(back.pageSetup.printArea).toBe('A1:H40');
    expect(back.protection).toBeDefined();
  });

  it('move rows and columns', async () => {
    const wb = data();
    // #region rows
    const ws = wb.sheet('Data')!;
    ws.insertRows(5, 2); // two empty rows before row 5
    ws.deleteRows(9); // row 9 goes
    ws.insertColumns('B'); // one column before B
    ws.deleteColumns('B');
    ws.insertCopiedRows(10, 3, 2); // copies of rows 3 and 4 before row 10
    // #endregion rows
    const back = await reread(wb);
    // Ten rows, and two in, one out, two more in within the range.
    expect(back.sheet('Report')!.cell('A1').formula).toBe('SUM(Data!B2:B13)');
    expect(back.sheet('Data')!.cell('A10').text).toBe('Item 3');
  });

  it('copy a sheet', async () => {
    const wb = data();
    wb.sheet('Data')!.cell('D1').formula = 'Data!B2*2';
    // #region copy
    const copy = wb.copySheet('Data'); // "Data (2)", as Excel names it
    wb.copySheet('Data', 'Spare'); // or a name of your own
    copy.name = 'March'; // formulas naming the sheet follow
    // #endregion copy
    const back = await reread(wb);
    expect(back.sheets.map((s) => s.name)).toEqual([
      'Data',
      'Report',
      'March',
      'Spare',
    ]);
    expect(back.sheet('March')!.cell('D1').formula).toBe('March!B2*2');
  });

  it('stream', async () => {
    const { readable, writable: destination } = new TransformStream<
      Uint8Array<ArrayBuffer>
    >();
    const written = new Response(readable).blob();
    const records = Array.from({ length: 50 }, (_, i) => ({ id: i, qty: 2 }));
    // #region write
    const writer = new WorkbookWriter();
    const saved = writer.readable.pipeTo(destination); // do not await yet
    const out = writer.addSheet('Orders');
    out.frozen = { rows: 1 }; // before the first row
    await out.addRow(['Id', 'Qty']);
    for (const { id, qty } of records) await out.addRow([id, qty]);
    await writer.close();
    await saved;
    // #endregion write
    const file = await written;
    // #region rows-of
    const reader = await WorkbookReader.open(file);
    let total = 0;
    for await (const row of reader.sheet('Orders')!.rows()) {
      if (row.number === 1) continue; // the header
      const qty = row.cell(2)?.value;
      if (qty?.kind === 'number') total += qty.value;
    }
    // #endregion rows-of
    expect(total).toBe(100);
  });

  it('read and write CSV', () => {
    const wb = data();
    // #region csv
    const csv = wb.sheet('Data')!.toCsv({ escapeFormulas: true }); // bytes
    const back = Workbook.readCsv(csv, { sheetName: 'Data' });
    const text = back.sheet('Data')!.toCsvText({ delimiter: ';' });
    // #endregion csv
    expect(text.replace('\uFEFF', '')).toMatch(/^Item;Qty\r?\nItem 2;2\r?\n/);
  });

  it('stream CSV', async () => {
    const input = 'id,name\n1,Kim\n2,Lee\n';
    const { readable, writable: destination } = new TransformStream<
      Uint8Array<ArrayBuffer>
    >();
    const written = new Response(readable).text();
    // #region csv-stream
    const writer = new CsvWriter({ escapeFormulas: true });
    const saved = writer.readable.pipeTo(destination); // do not await yet
    for await (const row of readCsvStream(input)) await writer.addRow(row);
    await writer.close();
    await saved;
    // #endregion csv-stream
    expect(await written).toMatch(/1,Kim\r?\n2,Lee/);
  });

  it('refuse to write what Excel would repair', async () => {
    const wb = data();
    const bytes = await wb.write();
    const ws = wb.sheet('Data')!;
    const said = vi.spyOn(console, 'error').mockImplementation(() => {});
    // #region refuse
    ws.merge('A1:B1');
    try {
      ws.merge('B1:C1'); // overlaps the first
    } catch (error) {
      if (!(error instanceof XcellError)) throw error;
      console.error(error.message); // names the cause; the sheet is as it was
    }
    // #endregion refuse
    expect(said.mock.calls).toEqual([[expect.stringMatching(/overlap/)]]);
    said.mockRestore();
    expect(ws.merges).toEqual(['A1:B1']);
    expect(new WriteError('x')).toBeInstanceOf(XcellError);
    // #region inspect
    const { sheets, parts, findings } = await inspect(bytes);
    // #endregion inspect
    expect(sheets[0]).toMatchObject({ name: 'Data', used: 'A1:B10' });
    expect(parts.length).toBeGreaterThan(3);
    expect(findings).toEqual([]);
  });
});
