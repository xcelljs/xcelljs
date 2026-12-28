import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { Workbook } from '../api';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { ZipReader, zipToBytes } from '../zip';

const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/**
 * The same part, binding SpreadsheetML to two spellings at once: the root
 * keeps `xmlns` and every element under it is spelled `x:`. Both stand for
 * the same namespace, so the part says exactly what it said before. Only
 * parts whose root binds the namespace with no prefix are touched, and
 * this fixture declares it nowhere else, so every unprefixed element in
 * such a part is in that namespace.
 */
function respell(text: string): string {
  const declaration = `xmlns="${MAIN}"`;
  const at = text.indexOf(declaration);
  if (at === -1) return text;
  const rootEnds = text.indexOf('>', at) + 1;
  const root = /<([A-Za-z_][\w.-]*)/.exec(text.slice(0, at))![1]!;
  // The root's own tags keep their spelling; everything between them
  // takes the other one.
  const closes = text.lastIndexOf(`</${root}>`);
  return (
    text
      .slice(0, rootEnds)
      .replace(declaration, `${declaration} xmlns:x="${MAIN}"`) +
    text
      .slice(rootEnds, closes)
      .replace(
        /<(\/?)([A-Za-z_][\w.-]*)([\s/>])/g,
        (whole, slash, name, after) =>
          name.includes(':') ? whole : `<${slash}x:${name}${after}`,
      ) +
    text.slice(closes)
  );
}

/** The same workbook, spelled the other way. */
async function twin(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await ZipReader.open(bytes);
  const entries: [string, Uint8Array][] = [];
  for (const entry of zip.entries) {
    const raw = await entry.bytes();
    entries.push([
      entry.name,
      entry.name.startsWith('xl/') && entry.name.endsWith('.xml')
        ? utf8Encode(respell(utf8Decode(raw)))
        : raw,
    ]);
  }
  return await zipToBytes(entries);
}

/** What the workbook holds, in a shape two workbooks can be compared by. */
function model(book: Workbook): unknown {
  return book.sheets.map((sheet) => ({
    name: sheet.name,
    dimension: sheet.dimension,
    width: sheet.column(1).width,
    merges: sheet.merges,
    cells: [...cells(sheet)],
  }));
}

function* cells(
  sheet: Workbook['sheets'][number],
): Generator<readonly [string, unknown, unknown]> {
  for (let row = 1; row <= 60; row++)
    for (let col = 1; col <= 8; col++) {
      const cell = sheet.cell(row, col);
      // A cell with only a style is still something the file holds, and
      // dropping it here would leave the style out of the comparison.
      if (cell.value.kind === 'empty' && cell.style.font?.bold !== true)
        continue;
      yield [`${row}:${col}`, cell.value, cell.style];
    }
}

describe('a part that spells the namespace with a prefix', () => {
  it('reads and writes the same workbook as one that spells it without', async () => {
    const original = readFileSync(
      join(FIXTURES, 'xlsx/xlsxwriter-features.xlsx'),
    );
    const plain = new Uint8Array(original);
    const prefixed = await twin(plain);
    // The twin really is spelled differently, or this test proves nothing.
    const zip = await ZipReader.open(prefixed);
    const sheet = utf8Decode(
      await zip.get('xl/worksheets/sheet1.xml')!.bytes(),
    );
    expect(sheet).toContain(`<worksheet xmlns="${MAIN}" xmlns:x="${MAIN}"`);
    expect(sheet).toContain('<x:sheetData>');
    expect(sheet).not.toContain('<sheetData>');

    const edited = await Promise.all(
      [plain, prefixed].map(async (bytes) => {
        const book = await Workbook.read(bytes);
        const first = book.sheets[0]!;
        first.cell('A50').value = 'added';
        first.cell('B50').value = 42;
        first.cell('C50').style = { font: { bold: true } };
        first.cell('A50').style = { font: { bold: true } };
        first.merge('D50:E50');
        first.column(1).width = 33;
        book.addSheet('Added').cell('A1').value = 'new tab';
        return await book.write();
      }),
    );

    const [fromPlain, fromPrefixed] = await Promise.all(
      edited.map(async (bytes) => model(await Workbook.read(bytes))),
    );
    expect(fromPrefixed).toEqual(fromPlain);
    // And the edits landed, so the comparison is not of two empty models.
    expect(JSON.stringify(fromPrefixed)).toContain('added');
    expect(JSON.stringify(fromPrefixed)).toContain('D50:E50');
    expect(JSON.stringify(fromPrefixed)).toContain('"bold":true');
  });
});
