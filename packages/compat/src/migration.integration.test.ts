/**
 * `apps/docs/migration.md` is where every refusal of compat sends its reader, so
 * the member an error names has to be found there, and what the page says of
 * a difference has to be so.
 */
import { readFileSync } from 'node:fs';
import { PassThrough, Readable } from 'node:stream';
import { describe, expect, it } from 'vitest';

import { PENDING_CELL } from './cell';
import { PENDING_COLUMN } from './column';
import { PENDING_DEFINED_NAMES } from './defined-names';
import ExcelJS from './index';
import { PENDING_PAGE_SETUP } from './page-setup';
import { PENDING_ROW } from './row';
import { PENDING_STREAM_WORKBOOK, PENDING_STREAM_WORKSHEET } from './stream';
import {
  PENDING_STREAM_READ_WORKBOOK,
  PENDING_STREAM_READ_WORKSHEET,
} from './stream-reader';
import { PENDING_TABLE } from './table';
import { PENDING_WORKBOOK } from './workbook';
import { PENDING_WORKSHEET } from './worksheet';

const PAGE = readFileSync(
  new URL('../../../apps/docs/migration.md', import.meta.url),
  'utf8',
);
const REFUSED = /## What it refuses\n([\s\S]*?)\n## /.exec(PAGE)![1]!;

function sheet() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.addRow(['a', 'b']);
  ws.addRow([1, 2]);
  return { wb, ws };
}

const table = (rows: number[][]) => ({
  name: 'T',
  ref: 'D1',
  columns: [{ name: 'x' }],
  rows,
});

describe('apps/docs/migration.md', () => {
  it('names every member that is refused', () => {
    const members = [
      PENDING_CELL,
      PENDING_COLUMN,
      PENDING_DEFINED_NAMES,
      PENDING_PAGE_SETUP,
      PENDING_ROW,
      PENDING_STREAM_READ_WORKBOOK,
      PENDING_STREAM_READ_WORKSHEET,
      PENDING_STREAM_WORKBOOK,
      PENDING_STREAM_WORKSHEET,
      PENDING_TABLE,
      PENDING_WORKBOOK,
      PENDING_WORKSHEET,
    ].flat();
    expect(members.filter((name) => !REFUSED.includes(`\`${name}\``))).toEqual(
      [],
    );
  });

  it('links to headings that are there', () => {
    const slugs = [...PAGE.matchAll(/^#+ (.*)$/gm)].map(([, title]) =>
      title!
        .toLowerCase()
        .replace(/[^\w -]/g, '')
        .replaceAll(' ', '-'),
    );
    const links = [...PAGE.matchAll(/\]\(#([^)]*)\)/g)].map(([, to]) => to);
    expect(links.length).toBeGreaterThan(5);
    expect(links.filter((to) => !slugs.includes(to!))).toEqual([]);
  });

  it.each<[string, () => unknown]>([
    ['workbook.model', () => (sheet().wb.model = {} as never)],
    ['workbook.media', () => (sheet().wb.media = [] as never)],
    ['worksheet.model', () => (sheet().ws.model = {} as never)],
    ['worksheet.state', () => (sheet().ws.state = 'hidden')],
    [
      'the state option',
      () => sheet().wb.addWorksheet('T', { state: 'hidden' } as never),
    ],
    ["the row style 'i'", () => sheet().ws.insertRow(2, [], 'i' as never)],
    ['a table with no rows', () => sheet().ws.addTable(table([]))],
    [
      'a row too long for its table',
      () => sheet().ws.addTable(table([[1, 2]])),
    ],
    [
      'a table’s place',
      () => ((sheet().ws.addTable(table([[1]])) as { ref: string }).ref = 'E1'),
    ],
    [
      'the header of a table',
      () => {
        const { ws } = sheet();
        ws.addTable(table([[1]]));
        ws.getCell('D1').value = 'y';
      },
    ],
    [
      'a picture’s filename',
      () =>
        sheet().wb.addImage({ filename: 'a.png', extension: 'png' } as never),
    ],
    ['a picture over one cell', () => sheet().ws.addImage(0, 'B2')],
    ['NaN', () => (sheet().ws.getCell('A1').value = NaN)],
    ['half an emoji', () => (sheet().ws.getCell('A1').value = '\ud83d')],
    [
      'a writer’s filename',
      () => new ExcelJS.stream.xlsx.WorkbookWriter({ filename: 'a' } as never),
    ],
    [
      'overlapping merges',
      () => {
        const { ws } = sheet();
        ws.mergeCells('A1:B1');
        ws.mergeCells('B1:C1');
      },
    ],
  ])('is right that %s is refused', (_, run) => {
    expect(run).toThrow();
  });

  it('is right about handles and frozen styles', () => {
    const { ws } = sheet();
    const cell = ws.getCell('A1');
    expect(ws.getCell('A1')).not.toBe(cell);
    cell.font = { size: 9 };
    expect(() => (cell.font!.bold = true)).toThrow(TypeError);
    cell.font = { ...cell.font, bold: true };
    expect(ws.getCell('A1').font).toEqual({ size: 9, bold: true });
  });

  it('is right about which cells share a style', async () => {
    const { wb, ws } = sheet();
    const bold = { font: { bold: true } };
    ws.getCell('A1').style = bold;
    ws.getCell('B1').style = bold;
    ws.getCell('B1').font = { italic: true };
    expect(ws.getCell('A1').font).toEqual({ bold: true });

    ws.mergeCells('A3:C3');
    ws.getCell('B3').font = { bold: true };
    expect(ws.getCell('A3').font).toEqual({ bold: true });
    ws.getCell('C3').style = {};
    ws.getCell('C3').font = { italic: true };
    expect(ws.getCell('A3').font).toEqual({ bold: true });

    const back = new ExcelJS.Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.worksheets[0]!;
    expect(read.getCell('A3').font?.bold).toBe(true);
    read.getCell('B3').font = { italic: true };
    expect(read.getCell('A3').font?.bold).toBe(true);

    ws.unMergeCells('A3:C3');
    ws.getCell('B3').font = { italic: true };
    expect(ws.getCell('A3').font).toEqual({ bold: true });
    ws.mergeCellsWithoutStyle('A4:B4');
    ws.getCell('B4').font = { bold: true };
    expect(ws.getCell('A4').font).not.toEqual({ bold: true });
  });

  it('is right about formulas and sheets', () => {
    const { wb, ws } = sheet();
    const other = wb.addWorksheet('O');
    other.getCell('A1').value = { formula: 'S!A2' };
    ws.insertRow(2, [0, 0]);
    expect(other.getCell('A1').formula).toBe('S!A3');
    ws.name = 'New';
    expect(other.getCell('A1').formula).toBe('New!A3');
    wb.removeWorksheet('New');
    expect(other.getCell('A1').formula).toBe('#REF!');
    expect(other.columns).toHaveLength(1);
    expect(wb.addWorksheet('Empty').columns).toEqual([]);
  });

  it('is right about reading and writing', async () => {
    const { wb } = sheet();
    const bytes = await wb.xlsx.writeBuffer();
    expect(Buffer.isBuffer(bytes)).toBe(false);
    const back = new ExcelJS.Workbook();
    await back.xlsx.read(Readable.from([Buffer.from(bytes)]));
    expect(back.worksheets[0]!.getCell('B2').value).toBe(2);
    expect('readFile' in wb.xlsx || 'writeFile' in wb.csv).toBe(false);
  });

  it('is right about CSV', async () => {
    const wb = new ExcelJS.Workbook();
    const text = '007,2.50,true,2026-11-27,1.5\r\n';
    const ws = await wb.csv.read(Readable.from([text]));
    expect(ws.getRow(1).values).toEqual([
      undefined,
      '007',
      '2.50',
      'true',
      '2026-11-27',
      1.5,
    ]);
    const bytes = await wb.csv.writeBuffer();
    expect(Buffer.from(bytes).toString()).toBe(`\ufeff${text}`);
    await expect(
      wb.csv.writeBuffer({ escapeFormulas: true } as never),
    ).rejects.toThrow(/escapeFormulas/);

    const dated = await wb.csv.read(Readable.from(['27/11/2026']), {
      sheetName: 'D',
      dateFormats: ['DD/MM/YYYY'],
    });
    expect(dated.getCell('A1').value).toEqual(new Date(Date.UTC(2026, 10, 27)));
  });

  it('is right about streaming', async () => {
    const stream = new PassThrough();
    stream.resume();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream });
    const ws = wb.addWorksheet('S');
    await ws.addRow([1]).commit();
    expect(() => (ws.columns = [{ width: 9 }])).toThrow();
    expect('addTable' in ws || 'addImage' in ws).toBe(false);
    await wb.commit();

    const grouped = new ExcelJS.stream.xlsx.WorkbookWriter();
    const row = grouped.addWorksheet('S').addRow([1]);
    row.outlineLevel = 1;
    await expect(async () => {
      await row.commit();
      await grouped.commit();
    }).rejects.toThrow(/grouping the rows/);
  });
});
