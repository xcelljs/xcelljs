import type { RowRecord } from './worksheet';

import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { SpreadsheetDocument } from './spreadsheet';
import { SheetDecoder } from './worksheet';

/**
 * The streaming reader feeds the decoder decompressed text in arbitrary
 * chunks. Decoding must not depend on where those chunks split — including in
 * the middle of a tag, an entity or raw-captured markup.
 */
const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const manifest = JSON.parse(
  readFileSync(join(FIXTURES, 'manifest.json'), 'utf8'),
) as {
  files: { file: string }[];
};

function decode(
  text: string,
  context: ConstructorParameters<typeof SheetDecoder>[0],
  size: number,
) {
  const rows: [number, RowRecord][] = [];
  const decoder = new SheetDecoder(context, (index, row) =>
    rows.push([index, row]),
  );
  for (let i = 0; i < text.length; i += size)
    decoder.write(text.slice(i, i + size));
  return { rows, sheet: decoder.end() };
}

describe.each(manifest.files)('$file', ({ file }) => {
  it('decodes the same rows for every chunk size', async () => {
    const pkg = await OpcPackage.open(readFileSync(join(FIXTURES, file)));
    const doc = await SpreadsheetDocument.open(pkg);
    const context = {
      sharedStrings: doc.sharedStrings,
      styles: doc.styles,
      dateSystem: doc.workbook.dateSystem,
    };
    for (const sheet of doc.sheets.filter((s) => s.worksheet)) {
      const text = await pkg.readText(sheet.partName);
      const whole = decode(text, context, text.length);
      // Rows equal what the in-memory reader built.
      expect(new Map(whole.rows)).toEqual(new Map(sheet.worksheet!.rows));
      const sizes = text.length > 50_000 ? [7, 4093] : [1, 2, 3, 5, 64];
      for (const size of sizes) {
        const chunked = decode(text, context, size);
        expect(
          chunked.rows,
          `${sheet.partName} in ${size}-char chunks`,
        ).toEqual(whole.rows);
        expect(chunked.sheet).toEqual(whole.sheet);
      }
    }
  });
});
