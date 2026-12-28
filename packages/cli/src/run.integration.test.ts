import { Workbook } from '@xcelljs/core';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

import { run } from './run';
import { book } from './testing/book';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** Runs the command the way the bin does: against the real file system. */
async function onDisk(
  body: string,
  ...args: string[]
): Promise<{ code: number; lines: string[] }> {
  const where = await mkdtemp(join(tmpdir(), 'xcell-validate-'));
  try {
    const file = join(where, 'book.xlsx');
    await writeFile(file, book({ '/xl/tables/table1.xml': body }));
    const lines: string[] = [];
    const code = await run([...args, file], (l) => lines.push(l));
    return { code, lines };
  } finally {
    await rm(where, { recursive: true, force: true });
  }
}

describe('xcell validate over a file on the disk', () => {
  it('reads the file itself and reports what is in it', async () => {
    const { code, lines } = await onDisk(
      `<table xmlns="${MAIN}" displayName="T" ref="A2:B1"/>`,
      'validate',
    );
    expect(code).toBe(1);
    expect(lines[0]).toContain('table-range-backwards');
    expect(lines.at(-1)).toBe('xcell validate: 1 finding in 1 file.');
  });

  it('says nothing is wrong with a file that is not', async () => {
    const { code, lines } = await onDisk(
      `<table xmlns="${MAIN}" displayName="T" ref="A1:B2"/>`,
      'validate',
    );
    expect(code).toBe(0);
    expect(lines).toEqual(['xcell validate: nothing to report in 1 file.']);
  });
});

describe('xcell convert over the real file system', () => {
  it('writes the file it says it wrote, and reads it back', async () => {
    const where = await mkdtemp(join(tmpdir(), 'xcell-convert-'));
    try {
      const made = new Workbook();
      const sheet = made.addSheet('\uD45C');
      sheet.cell('A1').value = '\uB620\uBC29\uAC01\uD558';
      sheet.cell('B1').value = 12.5;
      const from = join(where, 'book.xlsx');
      const csv = join(where, 'book.csv');
      const back = join(where, 'back.xlsx');
      await writeFile(from, await made.write());

      const lines: string[] = [];
      const out = (line: string) => lines.push(line);
      expect(
        await run(['convert', from, '-o', csv, '--encoding', 'cp949'], out),
      ).toBe(0);
      // The bytes really are CP949, not this runtime's default.
      expect([...(await readFile(csv))]).toEqual([
        0x8c, 0x63, 0xb9, 0xe6, 0xb0, 0xa2, 0xc7, 0xcf, 0x2c, 0x31, 0x32, 0x2e,
        0x35, 0x0d, 0x0a,
      ]);

      expect(
        await run(
          [
            'convert',
            csv,
            '-o',
            back,
            '--encoding',
            'cp949',
            '--sheet',
            '\uD45C',
          ],
          out,
        ),
      ).toBe(0);
      const reread = await Workbook.read(await readFile(back));
      expect(reread.sheets.map((one) => one.name)).toEqual(['\uD45C']);
      expect(reread.sheets[0]!.cell('A1').value).toEqual({
        kind: 'string',
        value: '\uB620\uBC29\uAC01\uD558',
      });
      expect(lines).toEqual([
        `xcell convert: wrote ${csv}`,
        `xcell convert: wrote ${back}`,
      ]);
    } finally {
      await rm(where, { recursive: true, force: true });
    }
  });
});
