import { writeFileSync } from 'node:fs';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { describe, expect, it } from 'vitest';

import { bytesOfBase64, readXlsxOptions } from './read-options';
import { Workbook } from './workbook';

/** Five rows of three cells, and a rule. */
async function file(): Promise<Uint8Array<ArrayBuffer>> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  for (let row = 0; row < 5; row++) ws.addRow([1, 2, 3]);
  ws.getCell('A1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
  return wb.xlsx.writeBuffer();
}
const base64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

// What ExcelJS does with each was measured with 4.4.0 (2027-01-02).
describe('the options for reading a file', () => {
  it('stops at too many rows or cells in a row, in ExcelJS’s words', async () => {
    const bytes = await file();
    const wb = new Workbook();
    wb.addWorksheet('Mine').getCell('A1').value = 'kept';
    await expect(wb.xlsx.load(bytes, { maxRows: 4 })).rejects.toThrow(
      /^Max row count \(4\) exceeded$/,
    );
    await expect(wb.xlsx.load(bytes, { maxCols: 2 })).rejects.toThrow(
      /^Max column count \(2\) exceeded$/,
    );
    // The workbook is what it was.
    expect(wb.getWorksheet('Mine')!.getCell('A1').value).toBe('kept');
    await wb.xlsx.load(bytes, { maxRows: 5, maxCols: 3 });
    expect(wb.worksheets[0]!.rowCount).toBe(5);
    for (const options of [null as never, {}, { maxRows: 0, maxCols: 0 }])
      await expect(wb.xlsx.load(bytes, options)).resolves.toBe(wb);
  });

  it('takes the limits of xcelljs, whose errors stay its own', async () => {
    const bytes = await file();
    const read = (options: Parameters<typeof readXlsxOptions>[0]) =>
      new Workbook().xlsx.load(bytes, options!);
    await expect(read({ limits: { maxCells: 14 } })).rejects.toThrow(
      /holds more than 14 cells/,
    );
    await expect(
      read({ maxRows: 9, limits: { maxRowCells: 2 } }),
    ).rejects.toThrow(/raise limits\.maxRowCells/);
    await expect(
      new Workbook().xlsx.load(new Uint8Array(3), { maxRows: 9 }),
    ).rejects.toThrow(/not a ZIP archive/);
    const other = new TypeError('other');
    expect(readXlsxOptions({ maxRows: 1 }).failure(other)).toBe(other);
  });

  it('keeps what `ignoreNodes` names, and refuses what it does not know', async () => {
    const bytes = await file();
    const wb = new Workbook();
    await wb.xlsx.load(bytes, { ignoreNodes: ['dataValidations'] });
    expect(wb.worksheets[0]!.getCell('A1').dataValidation).toMatchObject({
      type: 'list',
    });
    await expect(wb.xlsx.load(bytes, { maxrows: 4 } as never)).rejects.toThrow(
      /`maxrows` in the options for reading a file/,
    );
  });

  it('reads base64, as text or as the bytes of it, from anywhere', async () => {
    const bytes = await file();
    const text = base64(bytes);
    const rows = async (read: (wb: Workbook) => Promise<Workbook>) =>
      (await read(new Workbook())).worksheets[0]!.rowCount;
    const options = { base64: true };
    expect(await rows((wb) => wb.xlsx.load(text, options))).toBe(5);
    expect(await rows((wb) => wb.xlsx.load(Buffer.from(text), options))).toBe(
      5,
    );
    expect(
      await rows((wb) =>
        wb.xlsx.read(Readable.from([Buffer.from(text)]), options),
      ),
    ).toBe(5);
    const folder = await mkdtemp(join(tmpdir(), 'xcelljs-'));
    try {
      const path = join(folder, 'book.txt');
      writeFileSync(path, text);
      expect(await rows((wb) => wb.xlsx.readFile(path, options))).toBe(5);
    } finally {
      await rm(folder, { recursive: true });
    }
    await expect(
      new Workbook().xlsx.load(text, { base64: true, maxRows: 4 }),
    ).rejects.toThrow(/Max row count/);
  });

  it('takes the lines and the spelling for URLs that base64 comes in', async () => {
    const all = Uint8Array.from({ length: 256 }, (_, at) => at);
    const url = Buffer.from(all).toString('base64url');
    expect(await bytesOfBase64(url.replace(/(.{76})/g, '$1\r\n'))).toEqual(all);
  });

  it('says what is wrong with text that is not base64, or not said to be', async () => {
    const text = base64(await file());
    const load = (data: string, options?: { base64?: boolean }) =>
      new Workbook().xlsx.load(data, options);
    await expect(load(text)).rejects.toThrow(/`\{ base64: true \}`/);
    await expect(load('book.xlsx', { base64: true })).rejects.toThrow(
      /is base64 text, and this is not/,
    );
    await expect(
      load(`data:application/zip;base64,${text}`, { base64: true }),
    ).rejects.toThrow(/take off the `data:` address/);
  });
});
