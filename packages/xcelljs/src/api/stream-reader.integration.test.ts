import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { WorkbookReader } from './stream-reader';
import { Workbook } from './workbook';

/** P4: the streaming reader sees exactly what the in-memory reader sees, on every fixture. */
const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const manifest = JSON.parse(
  readFileSync(join(FIXTURES, 'manifest.json'), 'utf8'),
) as {
  files: { file: string }[];
};

/** The bytes as a stream of `size`-byte chunks. */
function chunked(bytes: Uint8Array, size: number): ReadableStream<Uint8Array> {
  let at = 0;
  return new ReadableStream({
    pull(controller) {
      if (at >= bytes.length) return controller.close();
      controller.enqueue(bytes.slice(at, at + size));
      at += size;
    },
  });
}

async function rowsOf(reader: WorkbookReader): Promise<unknown[]> {
  const out = [];
  for (const sheet of reader.sheets)
    for await (const row of sheet.rows())
      out.push([
        sheet.name,
        row.number,
        (row as unknown as { record: unknown }).record,
      ]);
  return out;
}

describe.each(manifest.files)('$file', ({ file }) => {
  it('reads the same rows from a stream, however it is chunked', async () => {
    const bytes = readFileSync(join(FIXTURES, file));
    const expected = await rowsOf(await WorkbookReader.open(new Blob([bytes])));
    for (const size of [1, 997, bytes.length]) {
      const reader = await WorkbookReader.open(chunked(bytes, size));
      expect(await rowsOf(reader)).toEqual(expected);
    }
    const workbook = await Workbook.read(chunked(bytes, 4096));
    expect(workbook.sheets.map((s) => s.name)).toEqual(
      (await Workbook.read(bytes)).sheets.map((s) => s.name),
    );
  });

  it('streams the same rows and cells as Workbook.read', async () => {
    const bytes = readFileSync(join(FIXTURES, file));
    // Blob input exercises reading compressed data from the source in chunks.
    const reader = await WorkbookReader.open(new Blob([bytes]));
    const workbook = await Workbook.read(bytes);
    const parts = (
      workbook as unknown as {
        document: {
          sheets: {
            entry: { name: string };
            worksheet?: { rows: Map<number, unknown> };
          }[];
        };
      }
    ).document;
    expect(reader.sheets.map((s) => s.name)).toEqual(
      workbook.sheets.map((s) => s.name),
    );
    for (const sheet of reader.sheets) {
      const expected = parts.sheets.find((s) => s.entry.name === sheet.name)!
        .worksheet!.rows;
      const seen = new Map<number, unknown>();
      for await (const row of sheet.rows()) {
        seen.set(row.number, (row as unknown as { record: unknown }).record);
      }
      expect(seen).toEqual(new Map(expected));
    }
  });
});
