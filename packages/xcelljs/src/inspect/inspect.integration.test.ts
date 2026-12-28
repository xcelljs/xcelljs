import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { inspect } from './inspect';

const FIXTURES = new URL('../../../../fixtures/', import.meta.url);

interface Manifest {
  readonly files: readonly { file: string; features?: readonly string[] }[];
}

const MANIFEST = JSON.parse(
  readFileSync(new URL('manifest.json', FIXTURES), 'utf8'),
) as Manifest;

const FILES = MANIFEST.files.map((one) => one.file);

function bytes(name: string): Uint8Array {
  return readFileSync(new URL(name, FIXTURES));
}

describe('over the corpus', () => {
  it('has a corpus to read', () => {
    expect(FILES.length).toBeGreaterThan(0);
  });

  it.each(FILES)('reads %s and names at least one tab', async (name) => {
    // Every file in the corpus, the two Excel does not open included:
    // inspect is not a gate, and a file worth asking about is often
    // one that is wrong.
    const got = await inspect(bytes(name));
    expect(got.sheets.length).toBeGreaterThan(0);
    expect(got.parts.length).toBeGreaterThan(0);
  });

  it.each(FILES)('says the same thing twice about %s', async (name) => {
    // The JSON a build reads must not move between runs, and must
    // hold no clock.
    const once = JSON.stringify(await inspect(bytes(name)));
    const twice = JSON.stringify(await inspect(bytes(name)));
    expect(twice).toBe(once);
  });

  it('carries through the parts the manifest says are there', async () => {
    // The manifest's `features` were written before any of this and
    // are the oracle: a VBA project, a custom XML item, a part
    // nothing points at, and a name that is not ASCII.
    const entry = MANIFEST.files.find((one) =>
      one.file.endsWith('synthetic-preservation.xlsm'),
    )!;
    expect(entry.features).toEqual(
      expect.arrayContaining([
        'vba-project',
        'custom-xml',
        'orphan-part',
        'non-ascii-part-name',
      ]),
    );
    const names = (await inspect(bytes(entry.file))).parts.map(
      (one) => one.name,
    );
    expect(names).toEqual(
      expect.arrayContaining([
        '/xl/vbaProject.bin',
        '/customXml/item1.xml',
        '/docProps/custom.xml',
        '/xl/media/이미지.png',
      ]),
    );
  });

  it('finds the table, chart and image the manifest lists', async () => {
    const entry = MANIFEST.files.find((one) =>
      one.file.endsWith('xlsxwriter-features.xlsx'),
    )!;
    expect(entry.features).toEqual(
      expect.arrayContaining(['table', 'chart', 'image']),
    );
    const types = (await inspect(bytes(entry.file))).parts.map(
      (one) => one.contentType,
    );
    expect(types).toEqual(
      expect.arrayContaining([
        'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
        'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      ]),
    );
    expect(types.some((one) => one?.startsWith('image/') === true)).toBe(true);
  });

  it('counts a sheet of two thousand rows', async () => {
    const got = await inspect(bytes('xlsx/xlsxwriter-constant-memory.xlsx'));
    expect(got.sheets[0]!.rows).toBe(2000);
    expect(got.sheets[0]!.used).toBe('A1:D2000');
  });

  it('reads an input that can only be read once', async () => {
    // A stream is gone once it is read, so nothing in here may open
    // the input a second time — `validate` is handed the package this
    // already opened, not the bytes again.
    const got = await inspect(
      new Blob([bytes('xlsx/xlsxwriter-values.xlsx') as BlobPart]).stream(),
    );
    expect(got.sheets[0]!.name).toBe('Values');
    expect(got.parts.length).toBeGreaterThan(0);
  });

  it('keeps a declared range that is wider than the cells', async () => {
    // openpyxl writes `A1:H21` for cells that stop at G.
    const got = await inspect(bytes('xlsx/openpyxl-basic.xlsx'));
    expect(got.sheets[0]!.declared).toBe('A1:H21');
    expect(got.sheets[0]!.used).toBe('A1:G21');
  });
});
