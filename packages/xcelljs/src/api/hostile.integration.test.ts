import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { inspect } from '../inspect';
import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError, XmlError, ZipError } from '../util/errors';
import { validate } from '../validate';
import { CsvWriter } from './csv-stream';
import { WorkbookReader } from './stream-reader';
import { Workbook } from './workbook';

const FIXTURE = new Uint8Array(
  readFileSync(
    new URL(
      '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
      import.meta.url,
    ),
  ),
);
const SHEET = '/xl/worksheets/sheet1.xml';

/** The fixture with one part changed. */
async function changed(
  part: string,
  change: (text: string) => string,
): Promise<Uint8Array> {
  const pkg = await OpcPackage.open(FIXTURE);
  pkg.setPart(part, utf8Encode(change(utf8Decode(await pkg.read(part)))));
  return await pkg.write();
}

/** Everything a file is put through; what a broken one may throw is ours. */
async function use(bytes: Uint8Array): Promise<void> {
  const steps: (() => Promise<unknown>)[] = [
    () => validate(bytes),
    () => inspect(bytes),
    async () => {
      const reader = await WorkbookReader.open(bytes);
      for (const sheet of reader.sheets) {
        await sheet.info();
        for await (const row of sheet.rows()) void row.values;
      }
    },
    async () => {
      const wb = await Workbook.read(bytes);
      for (const ws of wb.sheets) {
        void [ws.merges, ws.hyperlinks, ws.dataValidations, ws.tables];
        void [ws.conditionalFormats, ws.notes, ws.images, ws.pageSetup];
        ws.toCsvText();
      }
      wb.sheets[0]!.insertRows(2);
      // What is written has to open, or not be written.
      await Workbook.read(await wb.write()).catch((error: unknown) => {
        throw new Error('wrote a file it cannot read', { cause: error });
      });
    },
  ];
  for (const step of steps)
    await step().catch((error: unknown) => {
      if (!(error instanceof XcellError)) throw error;
    });
}

/** The same numbers every run (mulberry32). */
function numbers(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) % below;
  };
}

const VALUES =
  '|-1|0|1.5|NaN|1e309|4294967296|99999999999999999999|A0|XFE1|B2:A1|A1:XFD1048576|A1:|#REF!|__proto__|../../x|rId999'.split(
    '|',
  );

describe('a file somebody broke', () => {
  it('is read, or refused with an error of ours', async () => {
    const parts = new Map<string, string>();
    const pkg = await OpcPackage.open(FIXTURE);
    for (const name of pkg.partNames)
      if (/\.(?:xml|rels|vml)$/u.test(name))
        parts.set(name, utf8Decode(await pkg.read(name)));
    const names = [...parts.keys()];
    for (let seed = 1; seed <= 25; seed++) {
      const next = numbers(seed);
      const name = names[next(names.length)]!;
      const text = parts.get(name)!;
      const found = [...text.matchAll(/ (?!xmlns)[\w:]+="([^"]*)"/gu)];
      if (found.length === 0) continue;
      const { 0: whole, index } = found[next(found.length)]!;
      const value = VALUES[next(VALUES.length)]!;
      const to = whole.replace(/"[^"]*"/u, () => `"${value}"`);
      const broken = await OpcPackage.open(FIXTURE);
      broken.setPart(
        name,
        utf8Encode(
          text.slice(0, index) + to + text.slice(index + whole.length),
        ),
      );
      await use(await broken.write()).catch((error: unknown) => {
        throw new Error(`seed ${seed}: ${name}${whole} as${to}`, {
          cause: error,
        });
      });
    }
  }, 60_000);

  it('is refused so when its bytes are not text, or not deflated', async () => {
    const pkg = await OpcPackage.open(FIXTURE);
    pkg.setPart('/xl/workbook.xml', new Uint8Array([0x3c, 0xff]));
    const bad = await pkg.write();
    await expect(Workbook.read(bad)).rejects.toThrow(XmlError);
    await expect(inspect(bad)).rejects.toThrow('a part is not UTF-8 text');
    // The first part's data: a deflated block of a kind there is not.
    const torn = FIXTURE.slice();
    const view = new DataView(torn.buffer);
    const data = 30 + view.getUint16(26, true) + view.getUint16(28, true);
    torn.fill(0xff, data, data + 8);
    await expect(Workbook.read(torn)).rejects.toThrow(ZipError);
    await expect(Workbook.read(torn)).rejects.toThrow('is damaged');
  });

  it('gives no reference that names no range, and keeps it', async () => {
    const bytes = await changed(SHEET, (text) =>
      text
        .replace(
          '</sheetData>',
          '$&<mergeCells count="2"><mergeCell ref="H20:"/><mergeCell ref="H30:I30"/></mergeCells>',
        )
        .replace(/<hyperlink ref="[^"]*"/u, '<hyperlink ref="nowhere"')
        .replace(/(<dataValidation [^>]*sqref=")/u, '$1none '),
    );
    const before = (await Workbook.read(FIXTURE)).sheets[0]!;
    const wb = await Workbook.read(bytes);
    const ws = wb.sheets[0]!;
    expect(ws.merges).toEqual(['H30:I30']);
    expect(before.hyperlinks).toHaveLength(1);
    expect(ws.hyperlinks).toEqual([]);
    expect(ws.dataValidations).toEqual(before.dataValidations);
    const info = await (await WorkbookReader.open(bytes)).sheets[0]!.info();
    expect(info.merges).toEqual(ws.merges);
    expect(info.hyperlinks).toEqual(ws.hyperlinks);
    expect(info.dataValidations).toEqual(ws.dataValidations);
    ws.cell('A1').value = 'edited';
    const out = await OpcPackage.open(await wb.write());
    const text = utf8Decode(await out.read(SHEET));
    expect(text).toContain('<mergeCell ref="H20:"');
    expect(text).toContain('<hyperlink ref="nowhere"');
    expect(text).toContain('sqref="none ');
  });
});

describe('two tabs that are one part', () => {
  const twice = () =>
    changed('/xl/workbook.xml', (text) =>
      text.replace(
        /<sheet name="[^"]*" sheetId="\d+"([^>]*)\/>/u,
        '$&<sheet name="Again" sheetId="99"$1/>',
      ),
    );

  it('leaves the part to one when the other is taken out', async () => {
    const wb = await Workbook.read(await twice());
    const was = wb.sheets[0]!.cell('A1').value;
    wb.removeSheet('Again');
    wb.sheets[0]!.cell('Z1').value = 'edited';
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((s) => s.name)).not.toContain('Again');
    expect(back.sheets[0]!.cell('A1').value).toEqual(was);
    expect(back.sheets[0]!.cell('Z1').text).toBe('edited');
  });

  it('is written as it is, and not with an edit to one', async () => {
    const bytes = await twice();
    const wb = await Workbook.read(bytes);
    expect(await wb.write()).toEqual(bytes);
    wb.sheet('Again')!.cell('Z1').value = 'edited';
    await expect(wb.write()).rejects.toThrow(
      `and "Again" are one part of the file (${SHEET}); remove one of them to edit the other`,
    );
  });
});

describe('a CSV of a sheet with cells far apart', () => {
  it('is refused where it would never end', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('A1').value = 1;
    ws.cell('XFD1048576').value = 2;
    for (const write of [() => ws.toCsv(), () => ws.toCsvText()])
      expect(write).toThrow(
        "the sheet's cells reach XFD1048576, which is 17179869184 CSV fields",
      );
  });

  it('costs what is written, not a look at every cell', () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('B2').value = '=x';
    ws.cell('XFD4000').value = 2;
    const start = cpuMillis();
    const text = ws.toCsvText({ escapeFormulas: true });
    expect(cpuMillis() - start).toBeLessThan(1_000);
    const blank = ','.repeat(16_383);
    const lines = text.split('\r\n');
    expect(lines).toHaveLength(4_001);
    expect(lines[0]).toBe(blank);
    expect(lines[1]).toBe(`,'=x${blank.slice(1)}`);
    expect(new Set(lines.slice(2, 3_999))).toEqual(new Set([blank]));
    expect(lines[3_999]).toBe(`${blank}2`);
  });

  it('is what the stream writes', async () => {
    const ws = new Workbook().addSheet('S');
    ws.cell('C3').value = 'c';
    const writer = new CsvWriter();
    const read = new Response(writer.readable).bytes();
    for (const row of [
      ['', '', ''],
      ['', '', ''],
      ['', '', 'c'],
    ])
      await writer.addRow(row);
    await writer.close();
    expect(ws.toCsv()).toEqual(await read);
  });
});
