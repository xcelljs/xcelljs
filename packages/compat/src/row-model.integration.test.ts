import { describe, expect, it } from 'vitest';

import { partOf, repack } from './testing/package';
import { Workbook } from './workbook';

/** A sheet with a merge, a styled column and a styled row. */
function made(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.getColumn(6).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFFFF00' },
  };
  ws.getCell('A1').value = 'a';
  ws.getCell('C1').font = { bold: true };
  ws.mergeCells('D1:E1');
  ws.getCell('D1').value = 'merged';
  return wb;
}

const sheetXml = async (wb: Workbook) =>
  partOf(
    new Uint8Array(await wb.xlsx.writeBuffer()),
    'xl/worksheets/sheet1.xml',
  );

/** A sheet whose note carries markup of its own. */
async function noted(): Promise<Workbook> {
  const first = new Workbook();
  const sheet = first.addWorksheet('S');
  sheet.getCell('A1').value = 1;
  sheet.getCell('A1').note = 'n';
  const bytes = repack(new Uint8Array(await first.xlsx.writeBuffer()), {
    'xl/comments1.xml': (part) =>
      new TextEncoder().encode(
        new TextDecoder()
          .decode(part)
          .replace('</text>', '<!-- the file’s own --></text>'),
      ),
  });
  const wb = new Workbook();
  await wb.xlsx.load(bytes);
  return wb;
}

describe('row.model and the notes of its cells', () => {
  it('leaves a note a model says and takes back exactly as it was', async () => {
    const before = partOf(
      new Uint8Array(await (await noted()).xlsx.writeBuffer()),
      'xl/comments1.xml',
    );
    const wb = await noted();
    const ws = wb.getWorksheet('S')!;
    const said = (text: string) => ({
      address: 'A1',
      type: 2,
      value: 1,
      style: {},
      comment: { type: 'note', note: { texts: [{ text }] } },
    });
    // The second word on the cell puts the note back where it was, so
    // nothing is written and the file keeps its own markup.
    ws.getRow(1).model = {
      number: 1,
      cells: [said('temporary'), said('n')],
    } as never;
    expect(
      partOf(new Uint8Array(await wb.xlsx.writeBuffer()), 'xl/comments1.xml'),
    ).toBe(before);
  });
});

describe('row.model written back', () => {
  it('leaves the file exactly as it was', async () => {
    const before = await sheetXml(made());
    const wb = made();
    const row = wb.getWorksheet('S')!.getRow(1);
    row.model = row.model!;
    // Writing the row's height, hiding, outline or format again would
    // mark the row as carrying one of its own (`customFormat="1"`),
    // which a model put straight back never asked for — and a row
    // format takes precedence over the column's on an empty cell.
    expect(await sheetXml(wb)).toBe(before);
  });

  it('keeps the merge a model put back would throw away', async () => {
    const wb = made();
    const ws = wb.getWorksheet('S')!;
    ws.getRow(1).model = ws.getRow(1).model!;
    // ExcelJS builds the row's cells afresh and skips the covered ones,
    // so the same call leaves `<mergeCells>` empty (4.4.0 measured,
    // 2026-12-07).
    expect(await sheetXml(wb)).toContain('<mergeCell ref="D1:E1"/>');
    expect(ws.getCell('F1').fill).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFFFFF00' },
    });
  });
});
