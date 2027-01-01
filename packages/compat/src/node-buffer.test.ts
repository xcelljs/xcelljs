import { afterEach, describe, expect, it, vi } from 'vitest';

import { asBuffer } from './node-buffer';
import { WorkbookWriter } from './stream';
import { Workbook } from './workbook';

describe('asBuffer', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('gives a Buffer over the same bytes, and no others', () => {
    const bytes = new Uint8Array([0, 1, 2, 3]).subarray(1, 3);
    const buffer = asBuffer(bytes);
    expect(Buffer.isBuffer(buffer)).toBe(true);
    expect([...buffer]).toEqual([1, 2]);
    expect(buffer.buffer).toBe(bytes.buffer);
  });

  it('gives the bytes as they are where there is no Buffer', () => {
    vi.stubGlobal('Buffer', undefined);
    const bytes = new Uint8Array([1]);
    expect(asBuffer(bytes)).toBe(bytes);
  });
});

describe('the bytes ExcelJS gives as a Buffer', () => {
  it('are one here too', async () => {
    const wb = new Workbook();
    const nothing = await wb.csv.writeBuffer();
    wb.addWorksheet('S').getCell('A1').value = 'é';
    const id = wb.addImage({
      buffer: new Uint8Array([1, 2]),
      extension: 'png',
    });
    const writer = new WorkbookWriter();
    writer.addWorksheet('S').commit();
    await writer.commit();
    for (const bytes of [
      nothing,
      await wb.xlsx.writeBuffer(),
      await wb.csv.writeBuffer(),
      wb.getImage(id).buffer,
      wb.media[0]!.buffer,
      writer.stream!.read(),
    ])
      expect(Buffer.isBuffer(bytes)).toBe(true);
    expect(String(await wb.csv.writeBuffer())).toBe('\ufeffé\r\n');
    const text = (await wb.xlsx.writeBuffer()).toString(
      // @ts-expect-error what a `Uint8Array` declares takes no encoding
      'base64',
    );
    expect(text).toMatch(/^UEsD/);
  });
});
