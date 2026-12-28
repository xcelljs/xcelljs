import { Readable } from 'node:stream';
import { runInNewContext } from 'node:vm';
import { describe, expect, it } from 'vitest';

import { bytesOf, isBytes } from './input';
import { Workbook } from './workbook';

const three = new Uint8Array([1, 2, 3]);

describe('bytesOf', () => {
  it('hands on what the core takes as it is', async () => {
    for (const input of [
      three,
      three.buffer,
      new Blob([three]),
      new ReadableStream<Uint8Array>(),
    ])
      expect(await bytesOf(input)).toBe(input);
  });

  it('puts chunks together, though the next reuses their memory', async () => {
    const chunk = new Uint8Array(2);
    const reused = function* () {
      for (const at of [1, 3]) {
        chunk.set([at, at + 1]);
        yield chunk;
      }
    };
    const all = new Uint8Array([1, 2, 3, 4]);
    expect(await bytesOf(reused())).toEqual(all);
    expect(await bytesOf(Readable.from(reused()))).not.toBe(chunk);
    expect(
      await bytesOf(Readable.from([Buffer.from([1, 2]), Buffer.from([3, 4])])),
    ).toEqual(all);
  });

  it('refuses a stream that has made text of the bytes', async () => {
    const stream = Readable.from([Buffer.from('PK')], { objectMode: false });
    stream.setEncoding('utf8');
    await expect(bytesOf(stream)).rejects.toThrow('gives text');
  });

  it('refuses what is not bytes, rather than leave it out', async () => {
    const book = new Workbook();
    book.addWorksheet('S').addRow(['new']);
    const bytes = await book.xlsx.writeBuffer();
    for (const chunk of [0, 3, {}, null, new Uint16Array(1)]) {
      const held = new Workbook();
      held.addWorksheet('Old');
      const objects = [chunk, bytes] as Uint8Array[];
      await expect(held.xlsx.read(objects)).rejects.toThrow('something else');
      await expect(held.csv.read(objects)).rejects.toThrow('something else');
      expect(held.worksheets.map((sheet) => sheet.name)).toEqual(['Old']);
    }
  });

  it('knows bytes made in another realm', () => {
    expect(isBytes(runInNewContext('new Uint8Array(2)'))).toBe(true);
    expect(isBytes(Buffer.from('a'))).toBe(true);
  });
});
