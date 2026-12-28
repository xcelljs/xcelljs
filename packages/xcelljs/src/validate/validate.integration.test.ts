import type { Finding, RuleName } from './rules';

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { Workbook } from '../api';
import { OpcPackage } from '../opc';
import { WriteError } from '../util/errors';
import { RULES } from './rules';
import { validate } from './validate';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const FIXTURES = new URL('../../../../fixtures/', import.meta.url);

interface Manifest {
  readonly files: readonly { file: string; excelOpenable?: boolean }[];
}

const MANIFEST = JSON.parse(
  readFileSync(new URL('manifest.json', FIXTURES), 'utf8'),
) as Manifest;

/**
 * The corpus files the manifest marks `excelOpenable`. Excel opened
 * each of these without asking to repair it, so a word about any of
 * them is a word about a file that is well — the one thing a validator
 * must not do. The two the manifest does not mark are left out: nobody
 * has claimed Excel opens them.
 */
const OPENABLE = MANIFEST.files
  .filter((one) => one.excelOpenable === true)
  .map((one) => one.file);

describe('over the corpus', () => {
  it('has files Excel opened to read', () => {
    expect(OPENABLE.length).toBeGreaterThan(0);
  });

  it.each(OPENABLE)('says nothing about %s', async (name) => {
    expect(await validate(readFileSync(new URL(name, FIXTURES)))).toEqual([]);
  });

  it.each(OPENABLE)('says nothing about %s once written back', async (name) => {
    // Through the reader and out again: what xcelljs writes is held to
    // the same bar as what it was given.
    const wb = await Workbook.read(readFileSync(new URL(name, FIXTURES)));
    expect(await validate(await wb.write())).toEqual([]);
  });
});

/** A fixture with one part bent the way a broken file bends it. */
async function bent(
  part: string,
  change: (held: string) => string,
): Promise<Uint8Array> {
  const pkg = await OpcPackage.open(
    readFileSync(new URL('xlsx/xlsxwriter-features.xlsx', FIXTURES)),
  );
  const held = await pkg.readText(part);
  const made = change(held);
  expect(made).not.toBe(held);
  pkg.setPart(part, new TextEncoder().encode(made));
  return pkg.write();
}

describe('looking before a save', () => {
  const CASES: [
    rule: RuleName,
    part: string,
    change: (held: string) => string,
  ][] = [
    [
      'table-range-backwards',
      '/xl/tables/table1.xml',
      (held) => held.replace(/ref="[^"]*"/u, 'ref="A2:B1"'),
    ],
    [
      'flag-with-space',
      '/xl/drawings/drawing1.xml',
      (held) => held.replace('<a:xfrm', '<a:xfrm flipH=" true "'),
    ],
    [
      'ref-error-keeps-address',
      '/xl/worksheets/sheet1.xml',
      (held) => held.replace('<f>', '<f>#REF!A1+'),
    ],
    [
      'gradient-stop-without-color',
      '/xl/styles.xml',
      (held) =>
        held.replace(
          /<fills count="\d+">/u,
          (all) =>
            `${all}<fill><gradientFill><stop position="0"/></gradientFill></fill>`,
        ),
    ],
    [
      'gradient-out-of-range',
      '/xl/styles.xml',
      (held) =>
        held.replace(
          /<fills count="\d+">/u,
          (all) =>
            `${all}<fill><gradientFill><stop position="2"><color rgb="FFFF0000"/></stop></gradientFill></fill>`,
        ),
    ],
    [
      'empty-list',
      '/xl/worksheets/sheet1.xml',
      (held) => held.replace('</sheetData>', '</sheetData><hyperlinks/>'),
    ],
    [
      'merges-overlap',
      '/xl/worksheets/sheet1.xml',
      (held) =>
        held
          .replace(/<mergeCells.*<\/mergeCells>/su, '')
          .replace(
            '</sheetData>',
            '</sheetData><mergeCells count="2"><mergeCell ref="H1:I2"/><mergeCell ref="I2:J3"/></mergeCells>',
          ),
    ],
    [
      'cells-out-of-order',
      '/xl/worksheets/sheet1.xml',
      (held) =>
        held.replace(
          '</sheetData>',
          '<row r="900"/><row r="800"/></sheetData>',
        ),
    ],
    [
      'autofilter-without-header-row',
      '/xl/tables/table1.xml',
      (held) =>
        held.replace(
          /<table\b([^>]*)>/u,
          '<table$1 headerRowCount="0"><autoFilter ref="A6:D9"/>',
        ),
    ],
  ];

  it.each(CASES)(
    'refuses to write a workbook holding %s',
    async (rule, part, change) => {
      // Every one of these was measured surviving a read and a write
      // unchanged (2026-12-22): without this, reading somebody's
      // broken file and saving it gave a broken file back in silence.
      const wb = await Workbook.read(await bent(part, change));
      await expect(wb.write()).rejects.toThrow(WriteError);
      await expect(wb.write()).rejects.toThrow(rule);
    },
  );

  it.each(CASES)(
    'writes one holding %s when told to skip it',
    async (rule, part, change) => {
      const wb = await Workbook.read(await bent(part, change));
      expect((await wb.write({ skip: [rule] })).length).toBeGreaterThan(0);
    },
  );

  it('reports instead of refusing, and writes the same bytes', async () => {
    const [rule, part, change] = CASES[0]!;
    const told: Finding[][] = [];
    const reported = await (
      await Workbook.read(await bent(part, change))
    ).write({ check: 'report', onFindings: (found) => told.push([...found]) });
    const quiet = await (
      await Workbook.read(await bent(part, change))
    ).write({ check: 'off' });
    expect(told.map((one) => one.map((f) => f.rule))).toEqual([[rule]]);
    expect(reported).toEqual(quiet);
  });

  it('refuses a report with nowhere to report to', async () => {
    // Silence would look exactly like a clean file.
    const wb = await Workbook.read(
      await bent(...([CASES[0]![1], CASES[0]![2]] as const)),
    );
    await expect(wb.write({ check: 'report' })).rejects.toThrow('onFindings');
  });

  it('writes without looking when every rule is skipped', async () => {
    const [, part, change] = CASES[0]!;
    const wb = await Workbook.read(await bent(part, change));
    expect(
      (await wb.write({ skip: Object.keys(RULES) as RuleName[] })).length,
    ).toBeGreaterThan(0);
  });

  it('still lets a workbook that holds one be edited and written', async () => {
    // Reading forgives (P2); it is writing that stops. Setting back a
    // value that was read is a no-op the core promises, so it must not
    // be the thing that throws — the refusal for a formula given to a
    // cell lives in the streaming writer, which has no later chance.
    const bytes = await bent('/xl/worksheets/sheet1.xml', (held) =>
      held.replace('<f>', '<f>#REF!A1+'),
    );
    const wb = await Workbook.read(bytes);
    const cell = wb.sheets[0]!.cell('B5');
    expect(cell.formula).toContain('#REF!A1');
    const read = cell.value;
    cell.value = read;
    wb.sheets[0]!.insertRows(1, 1);
    await expect(wb.write()).rejects.toThrow('ref-error-keeps-address');
    expect(
      (await wb.write({ skip: ['ref-error-keeps-address'] })).length,
    ).toBeGreaterThan(0);
  });

  it('still writes a part whose bytes will not come back', async () => {
    // An image with a broken CRC was copied through without ever being
    // read. The cheap first read does read bytes, so it has to be
    // inside the same catch — measured 2026-12-22: outside it, this
    // file saved on 838f42c and threw ZipError here.
    const bytes = readFileSync(
      new URL('xlsx/xlsxwriter-features.xlsx', FIXTURES),
    );
    const name = new TextEncoder().encode('xl/media/image1.png');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let bent = 0;
    for (let at = 0; at + 30 <= bytes.length; at++) {
      const signature = view.getUint32(at, true);
      // The local header puts its name at 30 and its CRC at 14; the
      // central one at 46 and 16.
      const [names, crc] =
        signature === 0x04034b50
          ? [at + 30, at + 14]
          : signature === 0x02014b50
            ? [at + 46, at + 16]
            : [-1, -1];
      if (names === -1) continue;
      if (!name.every((byte, i) => bytes[names + i] === byte)) continue;
      view.setUint32(crc, 0xdeadbeef, true);
      bent += 1;
    }
    expect(bent).toBe(2);
    const wb = await Workbook.read(bytes);
    expect((await wb.write()).length).toBeGreaterThan(0);
  });

  it('says nothing about a part it could not have read', async () => {
    // A part carried through untouched (P2) saves whatever its markup
    // is. `validate` is looking at somebody else's file and says so;
    // a save may only stop for something measured.
    const pkg = await OpcPackage.open(
      readFileSync(new URL('xlsx/xlsxwriter-features.xlsx', FIXTURES)),
    );
    const held = new TextEncoder().encode('<p>\uac00</p>');
    const utf16 = new Uint8Array(held.length * 2 + 2);
    utf16[0] = 0xff;
    utf16[1] = 0xfe;
    for (const [at, byte] of held.entries()) utf16[2 + at * 2] = byte;
    pkg.setPart('/customXml/item1.xml', utf16, 'application/xml');
    const bytes = await pkg.write();
    await expect(validate(bytes)).rejects.toThrow('/customXml/item1.xml');
    const wb = await Workbook.read(bytes);
    const out = await wb.write();
    const back = await OpcPackage.open(out);
    expect(await back.read('/customXml/item1.xml')).toEqual(utf16);
  });
});

describe('over a part too big to arrive in one piece', () => {
  it('reads a formula that straddles the pieces', async () => {
    // The part is fed to the parser a chunk at a time, so nothing that
    // matters may depend on where a chunk happens to end. A megabyte
    // of rows puts the formula well past the first one.
    const rows = Array.from(
      { length: 20_000 },
      (_unused, n) =>
        `<row r="${String(n + 1)}"><c r="A${String(n + 1)}" t="str"><v>padding padding padding</v></c></row>`,
    ).join('');
    const pkg = OpcPackage.create();
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(
        `<worksheet xmlns="${MAIN}"><sheetData>${rows}<row r="20001"><c r="A20001"><f>#REF!A1+1</f></c></row></sheetData></worksheet>`,
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    expect(await validate(await pkg.write())).toEqual([
      {
        rule: 'ref-error-keeps-address',
        part: '/xl/worksheets/sheet1.xml',
        where: 'c[@r="A20001"]/f',
        message: '`#REF!A1+1` keeps a reference against `#REF!`',
      },
    ]);
  });
});

describe('a formula whose text arrives in pieces', () => {
  /**
   * A sheet with no table and no filter, so that the cheap read before a
   * save has nothing else to go on: with a table part present the
   * `table` marker drags the whole package in anyway, and a rule that
   * cannot see a split formula still looks as if it can.
   */
  async function bareSheetHolding(formula: string): Promise<Uint8Array> {
    const workbook = new Workbook();
    const sheet = workbook.addSheet('S');
    sheet.cell('A1').value = 1;
    sheet.cell('B1').value = 2;
    const pkg = await OpcPackage.open(await workbook.write());
    const part = '/xl/worksheets/sheet1.xml';
    const held = await pkg.readText(part);
    const made = held.replace('<v>2</v>', `<f>${formula}</f><v>2</v>`);
    expect(made).not.toBe(held);
    pkg.setPart(part, new TextEncoder().encode(made));
    return pkg.write();
  }

  const SPLIT: [what: string, formula: string][] = [
    ['a comment', '#REF<!--x-->!A1+1'],
    ['a CDATA section', '#REF<![CDATA[!A1]]>+1'],
    ['nothing', '#REF!A1+1'],
  ];

  it.each(SPLIT)('refuses a save with %s splitting it', async (_, formula) => {
    const workbook = await Workbook.read(await bareSheetHolding(formula));
    await expect(workbook.write()).rejects.toThrow(WriteError);
  });

  it.each(SPLIT)('reports %s through validate as well', async (_, formula) => {
    const found = await validate(await bareSheetHolding(formula));
    expect(found.map((one) => one.rule)).toEqual(['ref-error-keeps-address']);
  });

  it('still saves a string that merely says it, split or not', async () => {
    // The text is read whole, so what it says is judged whole: nothing
    // is against the error in any of these. The last one is the shape
    // that gathering the text could have broken — a whole `#REF!A1`
    // inside a string, with a comment on each side of it.
    for (const formula of [
      'IF(A1="#REF!x",1,0)',
      'IF(A1="#REF<!--x-->!x",1,0)',
      'IF(A1="<!--x-->#REF!A1<!--y-->",1,0)',
    ]) {
      const bytes = await bareSheetHolding(formula);
      expect(await validate(bytes)).toEqual([]);
      const workbook = await Workbook.read(bytes);
      await expect(workbook.write()).resolves.toBeInstanceOf(Uint8Array);
    }
  });
});

describe('a header row count spelled another way', () => {
  it('is a finding when the digits say zero', async () => {
    // Excel 16.118 showed no header row for `00` (2026-12-22), so the
    // filter has no header cells to draw its buttons on, which is the
    // repair that was measured for `0`.
    const bytes = await bent('/xl/tables/table1.xml', (held) =>
      held.replace('<table ', '<table headerRowCount="00" '),
    );
    const found = await validate(bytes);
    expect(found).toHaveLength(1);
    expect(found[0]).toMatchObject({
      rule: 'autofilter-without-header-row',
      // The spelling the part holds, not the number it stands for.
      message: 'the table says `headerRowCount="00"` and still holds a filter',
    });
  });

  it('is nothing when a space makes Excel read a header row', async () => {
    // Excel does not strip the space: asked what it made of
    // `headerRowCount=" 0 "` it showed a header row (16.118,
    // 2026-12-22), so that table has one and its filter is fine.
    const bytes = await bent('/xl/tables/table1.xml', (held) =>
      held.replace('<table ', '<table headerRowCount=" 0 " '),
    );
    expect(await validate(bytes)).toEqual([]);
  });
});

describe('where a report is asked to go', () => {
  it('refuses a report mode with no function to report to', async () => {
    // A report nowhere is a save that says nothing, which is the very
    // thing this check exists to stop.
    const workbook = await Workbook.read(
      await bent('/xl/tables/table1.xml', (held) =>
        held.replace(/ref="[^"]*"/u, 'ref="A2:B1"'),
      ),
    );
    for (const onFindings of [undefined, null, 'yes', {}]) {
      await expect(
        workbook.write({
          check: 'report',
          onFindings: onFindings as never,
        }),
      ).rejects.toThrow(WriteError);
    }
  });
});

describe('a totals formula through the document writer', () => {
  function built(): Workbook {
    const workbook = new Workbook();
    const sheet = workbook.addSheet('S');
    sheet.cell('A1').value = 'a';
    sheet.cell('A2').value = 1;
    sheet.addTable({
      name: 'T',
      ref: 'A1:A3',
      totalsRow: true,
      columns: [{ name: 'a', totalsFormula: '#REF!A1+1' }],
    });
    return workbook;
  }

  it('is refused at the save, not where the table is given', async () => {
    // Unlike a streaming sheet, this writer has a moment at which the
    // whole workbook can be looked at, so the refusal belongs there,
    // where `skip` can answer it.
    expect(() => built()).not.toThrow();
    await expect(built().write()).rejects.toThrow(WriteError);
  });

  it('is written when the rule is skipped', async () => {
    const bytes = await built().write({ skip: ['ref-error-keeps-address'] });
    const found = await validate(bytes);
    expect(found.map((one) => one.rule)).toContain('ref-error-keeps-address');
  });
});

describe('a second save landing in the middle of one', () => {
  it('cannot put a part into the save already under way', async () => {
    // `onFindings` runs between the look-over and the emit. A save
    // started from inside it commits its own parts, and for a file
    // nobody had edited those used to land in the very package about
    // to go out, behind the check.
    const workbook = await Workbook.read(
      await bent('/xl/tables/table1.xml', (held) =>
        held.replace('<table ', '<table headerRowCount="0" '),
      ),
    );
    let second: Promise<Uint8Array> | undefined;
    const first = await workbook.write({
      check: 'report',
      onFindings: () => {
        workbook.sheets[0]!.cell('B1').value = {
          kind: 'formula',
          formula: '#REF!A1+1',
        };
        second = workbook.write().catch(() => new Uint8Array());
      },
    });
    await second;
    const rules = (await validate(first)).map((one) => one.rule);
    expect(rules).not.toContain('ref-error-keeps-address');
    expect(rules).toContain('autofilter-without-header-row');
  });
});
