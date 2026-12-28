/**
 * `llms.txt` ships with the package for coding agents, who copy from it
 * without trying it first. Its examples stand here between `#region` lines
 * as code that is typed, linted and run, and are compared with the file, so
 * neither can change alone.
 */
import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';

import * as xcelljs from './index';
import {
  Workbook,
  WorkbookReader,
  WorkbookWriter,
  XcellError,
  toJsDate,
  validate,
} from './index';

const read = (path: string): string =>
  readFileSync(new URL(path, import.meta.url), 'utf8');

const LLMS = read('../llms.txt');

/** The lines without the indentation they share, and without blank ends. */
function dedent(text: string): string {
  const lines = text.replace(/^\n+|\s+$/g, '').split('\n');
  const indents = lines.filter(Boolean).map((l) => l.search(/\S/));
  return lines.map((l) => l.slice(Math.min(...indents))).join('\n');
}

const blocks = [...LLMS.matchAll(/^```ts\n([\s\S]*?)^```$/gm)].map(
  ([, code]) => {
    const [, names, body] =
      /^import \{([^}]*)\} from '@xcelljs\/core';\n([\s\S]*)$/.exec(code!)!;
    return {
      names: names!.split(',').map((name) => name.trim()),
      body: dedent(body!),
    };
  },
);

const regions = [
  ...read('./llms.integration.test.ts').matchAll(
    /^ *\/\/ #region \w+\n([\s\S]*?)^ *\/\/ #endregion \w+$/gm,
  ),
].map(([, code]) => dedent(code!));

async function create(): Promise<Uint8Array> {
  // #region create
  const wb = new Workbook();
  const ws = wb.addSheet('Sales');
  ws.row(1).style = { font: { bold: true } }; // first: new cells take it
  const header = ['Item', 'Qty', 'Price', 'Total', 'Sold'];
  header.forEach((name, i) => (ws.cell(1, i + 1).value = name));
  ws.cell('A2').value = 'Pen';
  ws.cell('B2').value = 3;
  ws.cell('C2').value = 1.5;
  ws.cell('D2').formula = 'B2*C2'; // no leading "=" needed
  ws.cell('E2').setDate(new Date(Date.UTC(2026, 0, 31)), 'utc');
  ws.cell('E2').style = { numberFormat: 'yyyy-mm-dd' };
  ws.column('A').width = 24;
  ws.frozen = { rows: 1 };
  ws.merge('A4:C4');
  const bytes = await wb.write(); // Uint8Array
  // #endregion create
  return bytes;
}

describe('the examples in llms.txt', () => {
  it('are the ones this file runs', () => {
    expect(blocks.map(({ body }) => body)).toEqual(regions);
  });

  // This file imports for all of them at once, so running them says
  // nothing about what each one's own import line leaves out.
  it('import exactly what they use of what the package exports', () => {
    for (const { names, body } of blocks) {
      const words = new Set(body.match(/\w+/g));
      const used = Object.keys(xcelljs).filter((name) => words.has(name));
      expect(names.toSorted()).toEqual(used.toSorted());
    }
  });

  it('create a workbook', async () => {
    const ws = (await Workbook.read(await create())).sheet('Sales')!;
    expect(ws.cell('D2').formula).toBe('B2*C2');
    expect(ws.cell('E2').text).toBe('2026-01-31');
    expect(ws.cell('E1').style.font!.bold).toBe(true);
  });

  it('read a workbook', async () => {
    const bytes = await create();
    // #region read
    const wb = await Workbook.read(bytes);
    const ws = wb.sheet('Sales');
    if (!ws) throw new Error('no such sheet');
    const rows: unknown[][] = [];
    for (const r of ws.rowNumbers()) {
      const row: unknown[] = [];
      for (const c of ws.rowCells(r)) {
        const { value } = ws.cell(r, c);
        // A formula carries the result Excel saved, if it saved one.
        const v = value.kind === 'formula' ? value.result : value;
        if (v === undefined || v.kind === 'empty') row[c - 1] = null;
        else if (v.kind === 'date') row[c - 1] = toJsDate(v.value, 'utc');
        // An error is its code, such as '#N/A'.
        else if (v.kind === 'error') row[c - 1] = v.code;
        else if (v.kind === 'richText')
          row[c - 1] = v.runs.map((run) => run.text).join('');
        else row[c - 1] = v.value; // number, string or boolean
      }
      rows.push(row);
    }
    // #endregion read
    expect(rows).toEqual([
      ['Item', 'Qty', 'Price', 'Total', 'Sold'],
      ['Pen', 3, 1.5, null, new Date(Date.UTC(2026, 0, 31))],
    ]);
  });

  it('edit a workbook', async () => {
    const bytes = await create();
    // #region edit
    const wb = await Workbook.read(bytes);
    const ws = wb.sheet('Sales')!;
    ws.insertRows(2, 1); // formulas, tables, charts, … follow
    ws.cell('A2').value = 'Ink';
    ws.cell('A1').note = 'Checked'; // a note, Excel's old comment
    ws.cell('A2').hyperlink = 'https://example.com';
    ws.addDataValidation('B2:B9', { type: 'list', values: ['1', '2'] });
    ws.addTable({ name: 'Sales', ref: 'A1:E3' }); // names from row 1
    const edited = await wb.write();
    // #endregion edit
    const back = (await Workbook.read(edited)).sheet('Sales')!;
    expect(back.cell('D3').formula).toBe('B3*C3');
    expect(back.tables[0]!.columns).toEqual([
      'Item',
      'Qty',
      'Price',
      'Total',
      'Sold',
    ]);
    expect(await validate(edited)).toEqual([]);
  });

  it('stream a large file', async () => {
    const { readable, writable: destination } = new TransformStream<
      Uint8Array<ArrayBuffer>
    >();
    const written = new Response(readable).blob();
    // #region write
    const writer = new WorkbookWriter();
    const saved = writer.readable.pipeTo(destination); // do not await yet
    const out = writer.addSheet('Data');
    await out.addRow(['Name', 'Qty']);
    for (let i = 1; i <= 1000; i++) await out.addRow([`Item ${i}`, i]);
    await writer.close();
    await saved;
    // #endregion write
    const file = await written;
    // #region rows
    const reader = await WorkbookReader.open(file);
    let sum = 0;
    for await (const row of reader.sheet('Data')!.rows()) {
      const qty = row.cell(2)?.value; // or row.values, from column A
      if (qty?.kind === 'number') sum += qty.value;
    }
    // #endregion rows
    expect(sum).toBe(500_500);
  });

  it('read and write CSV', () => {
    // #region csv
    const wb = Workbook.readCsv('id,name\n007,Kim'); // or bytes
    const id = wb.sheets[0]!.cell('A2').value; // the string '007'
    const csv = wb.sheets[0]!.toCsv({ escapeFormulas: true });
    // #endregion csv
    expect(id).toEqual({ kind: 'string', value: '007' });
    expect([...csv.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
  });

  it('check a file', async () => {
    const bytes = await create();
    const said = vi.spyOn(console, 'log').mockImplementation(() => {});
    // #region check
    const findings = await validate(bytes);
    for (const { rule, part, where, message } of findings)
      console.log(`${rule}: ${part} ${where}: ${message}`);
    // #endregion check
    expect(said).not.toHaveBeenCalled();
    said.mockRestore();
  });
});

describe('what llms.txt says', () => {
  it('names members that are there', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const on: Record<string, object> = {
      wb,
      ws,
      cell: ws.cell('A1'),
      writer: new WorkbookWriter(),
    };
    const named = [...LLMS.matchAll(/\b(wb|ws|cell|writer)\.([a-z]\w*)/gi)];
    expect(named.length).toBeGreaterThan(40);
    for (const [said, handle, member] of named)
      expect(member! in on[handle!]!, said).toBe(true);
  });

  it('is so about values, styles and dates', () => {
    const cell = new Workbook().addSheet('S').cell('A1');
    expect(cell.value).toEqual({ kind: 'empty' });
    cell.value = 3;
    expect(cell.value).toEqual({ kind: 'number', value: 3 });
    expect(Object.isFrozen(cell.value)).toBe(true);
    expect(Object.isFrozen(cell.style)).toBe(true);
    cell.style = { font: { bold: true } };
    cell.style = { font: { italic: true } };
    expect(cell.style.font).toMatchObject({ bold: true, italic: true });
    expect(() => (cell.value = new Date() as never)).toThrow(XcellError);
    cell.formula = '=1+1';
    expect(cell.value).toEqual({ kind: 'formula', formula: '1+1' });
  });

  it('is so about a workbook with no sheet', async () => {
    const wb = new Workbook();
    expect(wb.sheet('Sales')).toBeUndefined();
    await expect(wb.write()).rejects.toThrow(XcellError);
  });
});
