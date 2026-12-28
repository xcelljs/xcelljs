import type { ExcelDate } from '../model/date';
import type { CellValue } from '../model/value';

import { execFileSync } from 'node:child_process';
import {
  existsSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';

import { formatAddress, parseAddress } from '../model/address';
import { OpcPackage } from '../opc';
import { hasOpenpyxl } from '../testing/external';
import { assertNamespacesBound } from '../testing/namespaces';
import { utf8Decode } from '../util/bytes';
import { WriteError } from '../util/errors';
import { ZipReader } from '../zip';
import { withAttribute } from './attributes';
import { SpreadsheetDocument } from './spreadsheet';

const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const manifest = JSON.parse(
  readFileSync(join(FIXTURES, 'manifest.json'), 'utf8'),
) as {
  files: { file: string; excelOpenable: boolean; valueOracle?: boolean }[];
};
const spreadsheets = manifest.files.filter(
  (f) => f.file.endsWith('.xlsx') || f.file.endsWith('.xlsm'),
);

const tmp = mkdtempSync(join(tmpdir(), 'xcelljs-sheet-'));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));

async function open(file: string): Promise<SpreadsheetDocument> {
  return SpreadsheetDocument.open(
    await OpcPackage.open(readFileSync(join(FIXTURES, file))),
  );
}

/** Reads cells back with openpyxl: `{ "Sheet!A1": [value repr, number format] }`. */
function openpyxlRead(
  bytes: Uint8Array,
  cells: string[],
): Record<string, [string, string]> {
  const path = join(tmp, `check-${Math.random().toString(36).slice(2)}.xlsx`);
  writeFileSync(path, bytes);
  const script = [
    'import sys, json, openpyxl',
    'wb = openpyxl.load_workbook(sys.argv[1])',
    'out = {}',
    'for ref in json.loads(sys.argv[2]):',
    "    sheet, cell = ref.split('!')",
    '    c = wb[sheet][cell]',
    '    out[ref] = [repr(c.value), c.number_format]',
    'print(json.dumps(out))',
  ].join('\n');
  return JSON.parse(
    execFileSync('python3', ['-I', '-c', script, path, JSON.stringify(cells)], {
      encoding: 'utf8',
    }),
  ) as Record<string, [string, string]>;
}

function iso(date: ExcelDate): string {
  const pad = (n: number, w = 2) => String(n).padStart(w, '0');
  return (
    `${pad(date.year, 4)}-${pad(date.month)}-${pad(date.day)}T` +
    `${pad(date.hour)}:${pad(date.minute)}:${pad(date.second)}.${pad(date.millisecond, 3)}`
  );
}

interface OracleValue {
  type: string;
  value?: unknown;
  formula?: string;
  array?: string;
  result?: OracleValue;
}

function expectMatches(
  ours: CellValue,
  oracle: OracleValue,
  where: string,
): void {
  switch (oracle.type) {
    case 'string': {
      // openpyxl leaves control-character escapes (_x0001_) encoded; Excel decodes them (ST_Xstring).
      const expected = String(oracle.value).replace(
        /_x(00[01][0-9A-Fa-f])_/g,
        (_, hex: string) => String.fromCharCode(parseInt(hex, 16)),
      );
      const text =
        ours.kind === 'string'
          ? ours.value
          : ours.kind === 'richText'
            ? ours.runs.map((r) => r.text).join('')
            : undefined;
      expect(text, where).toBe(expected);
      break;
    }
    case 'number':
      expect(ours, where).toEqual({ kind: 'number', value: oracle.value });
      break;
    case 'boolean':
      expect(ours, where).toEqual({ kind: 'boolean', value: oracle.value });
      break;
    case 'error':
      expect(ours, where).toEqual({ kind: 'error', code: oracle.value });
      break;
    case 'date':
      expect(ours.kind, where).toBe('date');
      if (ours.kind === 'date')
        expect(iso(ours.value), where).toBe(oracle.value);
      break;
    case 'time':
      // openpyxl reads small serials (including 1900-01-01) as a bare time; compare the time part.
      expect(ours.kind, where).toBe('date');
      if (ours.kind === 'date')
        expect(iso(ours.value).slice(11), where).toBe(oracle.value);
      break;
    case 'formula':
      expect(ours.kind, where).toBe('formula');
      if (ours.kind !== 'formula') break;
      // openpyxl expands shared-formula members; the file stores them empty.
      if (!(ours.shared && ours.shared.ref === undefined)) {
        expect(`=${ours.formula}`, where).toBe(oracle.formula);
      }
      if (oracle.array) expect(ours.array?.ref, where).toBe(oracle.array);
      if (oracle.result) {
        expect(ours.result, `${where} result`).toBeDefined();
        if (ours.result)
          expectMatches(ours.result, oracle.result, `${where} result`);
      }
      break;
    default:
      throw new Error(`${where}: oracle type ${oracle.type} not handled`);
  }
}

describe('decoding matches openpyxl', () => {
  for (const { file } of manifest.files.filter((f) => f.valueOracle)) {
    const oraclePath = join(
      FIXTURES,
      'values',
      `${file.split('/').pop()}.json`,
    );
    it(file, async () => {
      expect(
        existsSync(oraclePath),
        `run scripts/fixtures/dump_values.py`,
      ).toBe(true);
      const oracle = JSON.parse(readFileSync(oraclePath, 'utf8')) as {
        sheets: Record<string, Record<string, OracleValue>>;
      };
      const doc = await open(file);
      for (const [sheetName, cells] of Object.entries(oracle.sheets)) {
        const sheet = doc.sheet(sheetName)?.worksheet;
        expect(sheet, sheetName).toBeDefined();
        let compared = 0;
        for (const [ref, expected] of Object.entries(cells)) {
          const { row, col } = parseAddress(ref)!;
          const cell = sheet!.cell(row, col);
          expect(cell, `${sheetName}!${ref}`).toBeDefined();
          expectMatches(cell!.value, expected, `${sheetName}!${ref}`);
          compared++;
        }
        // And nothing openpyxl considers empty decodes to a value.
        let ours = 0;
        for (const row of sheet!.rows.values())
          for (const c of row.cells.values())
            if (c.value.kind !== 'empty') ours++;
        expect(ours, `${sheetName}: non-empty cells`).toBe(compared);
      }
    });
  }
});

describe.each(spreadsheets)('$file', ({ file }) => {
  it('decodes every sheet and writes back unchanged when nothing was edited', async () => {
    const doc = await open(file);
    expect(doc.sheets.length).toBeGreaterThan(0);
    expect(doc.isModified).toBe(false);
    const written = await doc.write();
    const [a, b] = await Promise.all([
      ZipReader.open(readFileSync(join(FIXTURES, file))),
      ZipReader.open(written),
    ]);
    for (const entry of a.entries) {
      expect((await b.get(entry.name)!.raw()).data, entry.name).toEqual(
        (await entry.raw()).data,
      );
    }
  });
});

describe.each(spreadsheets)('editing one cell of $file', ({ file }) => {
  // The preservation invariant (P2/P3) for every fixture: change one cell and
  // nothing else may change — not other cells' values, styles or raw
  // attributes, and the result must still be well-formed XML.
  it('changes only that cell', async () => {
    const before = await open(file);
    const after = await open(file);
    const handle = after.sheets.find((s) => s.worksheet)!;
    const used = handle.worksheet!.usedRange();
    const row = (used?.bottom ?? 0) + 1;
    handle.worksheet!.setCell(row, 1, { kind: 'string', value: 'edited' });
    const written = await after.write();

    const zip = await ZipReader.open(written);
    for (const entry of zip.entries.filter((e) =>
      /\.(xml|rels)$/.test(e.name),
    )) {
      const text = utf8Decode(await entry.bytes());
      expect(() => assertNamespacesBound(text), entry.name).not.toThrow();
    }

    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    for (const sheet of before.sheets) {
      const original = sheet.worksheet;
      if (!original) continue;
      const now = reread.sheet(sheet.entry.name)!.worksheet!;
      for (const [r, rowRecord] of original.rows) {
        for (const [c, cell] of rowRecord.cells) {
          const where = `${sheet.entry.name}!${formatAddress({ row: r, col: c })}`;
          const copy = now.cell(r, c);
          expect(copy, where).toBeDefined();
          expect(copy!.value, where).toEqual(cell.value);
          expect(copy!.style, where).toBe(cell.style);
          expect(copy!.attributes, where).toEqual(cell.attributes);
          expect(copy!.extra, where).toBe(cell.extra);
          expect(copy!.inlineXml, where).toBe(cell.inlineXml);
        }
      }
    }
    expect(
      reread.sheet(handle.entry.name)!.worksheet!.cell(row, 1)!.value,
    ).toEqual({
      kind: 'string',
      value: 'edited',
    });
  });
});

describe.each(spreadsheets)('row and column edits in $file', ({ file }) => {
  it('change only the edited rows and columns', async () => {
    const before = await open(file);
    const after = await open(file);
    const handle = after.sheets.find((s) => s.worksheet)!;
    const sheet = handle.worksheet!;
    const lastRow = (sheet.usedRange()?.bottom ?? 0) + 3;
    sheet.updateRow(lastRow, (a) =>
      withAttribute(withAttribute(a, 'ht', '33'), 'customHeight', '1'),
    );
    sheet.updateColumn(30, (a) =>
      withAttribute(withAttribute(a, 'width', '21'), 'customWidth', '1'),
    );
    const written = await after.write();

    const zip = await ZipReader.open(written);
    const original = await ZipReader.open(readFileSync(join(FIXTURES, file)));
    for (const entry of zip.entries.filter((e) =>
      /\.(xml|rels)$/.test(e.name),
    )) {
      const text = utf8Decode(await entry.bytes());
      expect(() => assertNamespacesBound(text), entry.name).not.toThrow();
    }
    // Only the edited sheet differs, besides [Content_Types].xml (always
    // re-emitted) and the stale calc chain dropped on modification with its
    // relationship.
    const changed: string[] = [];
    for (const entry of original.entries) {
      const copy = zip.get(entry.name);
      if (
        !copy ||
        !Buffer.from((await copy.raw()).data).equals(
          Buffer.from((await entry.raw()).data),
        )
      )
        changed.push(entry.name);
    }
    const calcChain = original.get('xl/calcChain.xml')
      ? ['xl/_rels/workbook.xml.rels', 'xl/calcChain.xml']
      : [];
    expect(changed.filter((n) => n !== '[Content_Types].xml').sort()).toEqual(
      [handle.partName.slice(1), ...calcChain].sort(),
    );
    // Text after </sheetData> is untouched.
    const name = handle.partName.slice(1);
    const tail = (xml: string) => {
      const end = /<\/(?:\w+:)?sheetData>|<(?:\w+:)?sheetData\/>/.exec(xml)!;
      return xml.slice(end.index + end[0].length);
    };
    expect(tail(utf8Decode(await zip.get(name)!.bytes()))).toBe(
      tail(utf8Decode(await original.get(name)!.bytes())),
    );

    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    const now = reread.sheet(handle.entry.name)!.worksheet!;
    for (const [r, row] of before.sheet(handle.entry.name)!.worksheet!.rows)
      expect(now.rowAttributes(r), `row ${r}`).toEqual(row.attributes);
    for (const range of before.sheet(handle.entry.name)!.worksheet!.columns
      .ranges)
      expect(now.columnAttributes(range.min), `col ${range.min}`).toEqual(
        range.attributes,
      );
    expect(now.rowAttributes(lastRow)).toEqual([
      { name: 'ht', value: '33' },
      { name: 'customHeight', value: '1' },
    ]);
    expect(now.columnAttributes(30)).toEqual([
      { name: 'width', value: '21' },
      { name: 'customWidth', value: '1' },
    ]);
  });
});

describe('editing', () => {
  it('rewrites only the edited sheet and appends to the shared strings', async () => {
    const doc = await open('xlsx/xlsxwriter-features.xlsx');
    const report = doc.sheet('Report')!;
    report.worksheet!.setCell(2, 2, { kind: 'number', value: 99 });
    report.worksheet!.setCell(20, 1, { kind: 'string', value: '새 문자열' });
    const written = await doc.write();

    const [a, b] = await Promise.all([
      ZipReader.open(
        readFileSync(join(FIXTURES, 'xlsx/xlsxwriter-features.xlsx')),
      ),
      ZipReader.open(written),
    ]);
    const changed: string[] = [];
    for (const entry of a.entries) {
      const copy = b.get(entry.name)!;
      const same = Buffer.from((await copy.raw()).data).equals(
        Buffer.from((await entry.raw()).data),
      );
      if (!same) changed.push(entry.name);
    }
    expect(changed.sort()).toEqual([
      '[Content_Types].xml',
      'xl/sharedStrings.xml',
      'xl/worksheets/sheet1.xml',
    ]);
    // B5 holds =SUM(B2:B4), so the workbook asks Excel to recalculate —
    // and this file already says so, so the part is left as it is.
    const workbook = utf8Decode(await b.get('xl/workbook.xml')!.bytes());
    expect(workbook).toContain('fullCalcOnLoad="1"');
    const sheet = utf8Decode(await b.get('xl/worksheets/sheet1.xml')!.bytes());
    // Everything outside sheetData is the original text.
    const original = utf8Decode(
      await a.get('xl/worksheets/sheet1.xml')!.bytes(),
    );
    const tail = (xml: string) => xml.slice(xml.indexOf('</sheetData>'));
    expect(tail(sheet)).toBe(tail(original));

    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    expect(reread.sheet('Report')!.worksheet!.cell(2, 2)!.value).toEqual({
      kind: 'number',
      value: 99,
    });
    expect(reread.sheet('Report')!.worksheet!.cell(20, 1)!.value).toEqual({
      kind: 'string',
      value: '새 문자열',
    });
    if (hasOpenpyxl) {
      expect(openpyxlRead(written, ['Report!B2', 'Report!A20'])).toEqual({
        'Report!B2': ['99', 'General'],
        'Report!A20': ["'새 문자열'", 'General'],
      });
    }
  });

  it('interns a new style by appending records and leaves existing ones in place', async () => {
    const doc = await open('xlsx/openpyxl-basic.xlsx');
    const styles = doc.styles;
    const before = styles.formatCount;
    const sheet = doc.sheet('Data')!.worksheet!;
    const cell = sheet.cell(3, 2)!;
    const base = styles.resolve(cell.style);
    const bold = styles.intern(
      { ...base, font: { ...base.font, bold: true } },
      cell.style,
    );
    expect(bold).toBe(before);
    // Interning the same style again reuses the record.
    expect(
      styles.intern(
        { ...base, font: { ...base.font, bold: true } },
        cell.style,
      ),
    ).toBe(bold);
    sheet.setCell(3, 2, cell.value, bold);
    const written = await doc.write();

    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    expect(reread.styles.formatCount).toBe(before + 1);
    expect(reread.styles.resolve(bold).font.bold).toBe(true);
    // The cell next to it still has its old style.
    expect(reread.sheet('Data')!.worksheet!.cell(3, 3)!.style).toBe(
      sheet.cell(3, 3)!.style,
    );
    if (hasOpenpyxl) {
      const script = [
        'import sys, openpyxl',
        'ws = openpyxl.load_workbook(sys.argv[1])["Data"]',
        'print(ws["B3"].font.b, ws["C3"].font.b, ws["B3"].value)',
      ].join('\n');
      const path = join(tmp, 'bold.xlsx');
      writeFileSync(path, written);
      expect(
        execFileSync('python3', ['-I', '-c', script, path], {
          encoding: 'utf8',
        }).trim(),
      ).toBe('True False 2');
    }
  });

  it('writes dates with a date format when the cell has none', async () => {
    const doc = await open('xlsx/xlsxwriter-values.xlsx');
    const sheet = doc.sheet('Values')!.worksheet!;
    const date = {
      year: 2026,
      month: 11,
      day: 5,
      hour: 0,
      minute: 0,
      second: 0,
      millisecond: 0,
    };
    sheet.setCell(10, 1, { kind: 'date', value: date });
    sheet.setCell(10, 2, {
      kind: 'date',
      value: { ...date, hour: 9, minute: 30 },
    });
    const written = await doc.write();
    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    const values = reread.sheet('Values')!.worksheet!;
    expect(values.cell(10, 1)!.value).toEqual({ kind: 'date', value: date });
    expect(reread.styles.resolve(values.cell(10, 1)!.style).numberFormat).toBe(
      'mm-dd-yy',
    );
    expect(reread.styles.resolve(values.cell(10, 2)!.style).numberFormat).toBe(
      'm/d/yy h:mm',
    );
    if (hasOpenpyxl) {
      expect(openpyxlRead(written, ['Values!A10', 'Values!B10'])).toEqual({
        'Values!A10': ['datetime.datetime(2026, 11, 5, 0, 0)', 'mm-dd-yy'],
        'Values!B10': ['datetime.datetime(2026, 11, 5, 9, 30)', 'm/d/yy h:mm'],
      });
    }
  });

  it('keeps the namespace prefix and unknown extensions of an OpenXML SDK sheet', async () => {
    const doc = await open('xlsx/synthetic-cells.xlsx');
    const sheet = doc.sheet('Cells')!.worksheet!;
    sheet.setCell(7, 1, { kind: 'string', value: 'added' });
    sheet.setCell(7, 2, { kind: 'number', value: 7 });
    const written = await doc.write();
    const zip = await ZipReader.open(written);
    const xml = utf8Decode(await zip.get('xl/worksheets/sheet1.xml')!.bytes());
    // No shared strings part: new text is written inline instead of adding one.
    expect(xml).toContain(
      '<x:row r="7"><x:c r="A7" t="inlineStr"><x:is><x:t>added</x:t></x:is></x:c><x:c r="B7"><x:v>7</x:v></x:c></x:row>',
    );
    expect(xml).not.toMatch(/<(row|c|v) /);
    expect(xml).toContain(
      '<keep xmlns="urn:xcelljs:test">unknown extension</keep>',
    );
    expect(xml).toContain('<x:dimension ref="A1:D7"/>');
    // Implicit row and cell positions are made explicit; the shared formula group is intact.
    expect(xml).toContain('<x:row r="3"><x:c r="A3" t="inlineStr">');
    expect(xml).toContain(
      '<x:c r="C1"><x:f t="shared" ref="C1:C3" si="0">B1*10</x:f><x:v>10</x:v></x:c>',
    );
    expect(zip.get('xl/sharedStrings.xml')).toBeUndefined();
    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    expect(reread.sheet('Cells')!.worksheet!.cell(7, 1)!.value).toEqual({
      kind: 'string',
      value: 'added',
    });
    if (hasOpenpyxl) {
      expect(
        openpyxlRead(written, ['Cells!A7', 'Cells!C2', 'Cells!A2']),
      ).toEqual({
        'Cells!A7': ["'added'", 'General'],
        'Cells!C2': ["'=B2*10'", 'General'],
        'Cells!A2': ["'rich inline'", 'General'],
      });
    }
  });

  it('keeps the content types of a macro-enabled workbook and its VBA project', async () => {
    const file = 'xlsx/synthetic-preservation.xlsm';
    const original = await OpcPackage.open(readFileSync(join(FIXTURES, file)));
    const doc = await open(file);
    // The sheet holds =1+1, so editing it also rewrites workbook.xml (fullCalcOnLoad).
    doc.sheets[0]!.worksheet!.setCell(2, 1, {
      kind: 'string',
      value: 'edited',
    });
    doc.addSheet('Added');
    const written = await doc.write();
    const reread = await OpcPackage.open(written);
    for (const part of original.partNames) {
      if (part === '/xl/calcChain.xml') continue; // dropped as stale on modification
      expect(reread.contentTypeOf(part), part).toBe(
        original.contentTypeOf(part),
      );
    }
    expect(reread.contentTypeOf('/xl/workbook.xml')).toBe(
      'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
    );
    const [a, b] = await Promise.all([
      ZipReader.open(readFileSync(join(FIXTURES, file))),
      ZipReader.open(written),
    ]);
    expect((await b.get('xl/vbaProject.bin')!.raw()).data).toEqual(
      (await a.get('xl/vbaProject.bin')!.raw()).data,
    );
    expect(utf8Decode(await b.get('xl/workbook.xml')!.bytes())).toContain(
      'fullCalcOnLoad="1"',
    );
  });

  it('passes data-table formula attributes through unchanged', async () => {
    const sheetXml =
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      '<row r="2"><c r="B2"><f t="dataTable" ref="B2:D4" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>5</v></c>' +
      '<c r="C2" t="str"><f ca="1">"a"&amp;CHAR(1)</f><v>a_x0001_</v></c></row></sheetData></worksheet>';
    const { WorksheetPart } = await import('./worksheet');
    const { StylesPart } = await import('./styles');
    const context = {
      sharedStrings: undefined,
      styles: StylesPart.create(),
      dateSystem: 1900 as const,
    };
    const sheet = WorksheetPart.parse(sheetXml, context);
    expect(sheet.cell(2, 3)!.value).toEqual({
      kind: 'formula',
      formula: '"a"&CHAR(1)',
      result: { kind: 'string', value: 'a\u0001' },
    });
    sheet.setCell(3, 1, { kind: 'number', value: 1 });
    const xml = sheet.serialize(context)!;
    expect(xml).toContain(
      '<c r="B2"><f t="dataTable" ref="B2:D4" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>5</v></c>',
    );
    expect(xml).toContain(
      '<c r="C2" t="str"><f ca="1">"a"&amp;CHAR(1)</f><v>a_x0001_</v></c>',
    );
  });

  it('refuses edits that would orphan shared or array formula cells', async () => {
    const doc = await open('xlsx/synthetic-cells.xlsx');
    const sheet = doc.sheet('Cells')!.worksheet!;
    expect(() => sheet.setCell(1, 3, { kind: 'number', value: 1 })).toThrow(
      /anchor of a shared formula/,
    );
    // A member of the group can be replaced.
    sheet.setCell(2, 3, { kind: 'number', value: 1 });

    const values = (await open('xlsx/xlsxwriter-values.xlsx')).sheet(
      'Values',
    )!.worksheet!;
    expect(() => values.setCell(7, 4, { kind: 'number', value: 1 })).toThrow(
      /inside the array formula D6:D7/,
    );
    expect(() => values.setCell(7, 4, { kind: 'number', value: 1 })).toThrow(
      WriteError,
    );
  });

  it('enforces write-time limits', async () => {
    const doc = await open('xlsx/xlsxwriter-values.xlsx');
    const sheet = doc.sheet('Values')!.worksheet!;
    expect(() =>
      sheet.setCell(1_048_577, 1, { kind: 'number', value: 1 }),
    ).toThrow(/row out of range/);
    expect(() =>
      sheet.setCell(1, 16_385, { kind: 'number', value: 1 }),
    ).toThrow(/column out of range/);
    sheet.setCell(11, 1, { kind: 'number', value: Number.NaN });
    await expect(doc.write()).rejects.toThrow(/NaN cannot be stored/);

    const doc2 = await open('xlsx/xlsxwriter-values.xlsx');
    doc2
      .sheet('Values')!
      .worksheet!.setCell(11, 1, { kind: 'string', value: 'x'.repeat(32_768) });
    await expect(doc2.write()).rejects.toThrow(/Excel allows 32767/);
  });
});

describe('new workbooks', () => {
  it('creates a workbook openpyxl can read', async () => {
    const doc = SpreadsheetDocument.create();
    const sheet = doc.addSheet('Report').worksheet!;
    doc.addSheet('빈 시트');
    sheet.setCell(1, 1, { kind: 'string', value: 'name' });
    sheet.setCell(1, 2, { kind: 'number', value: 1.5 });
    sheet.setCell(2, 1, { kind: 'boolean', value: true });
    sheet.setCell(2, 2, {
      kind: 'formula',
      formula: 'B1*2',
      result: { kind: 'number', value: 3 },
    });
    sheet.setCell(3, 1, {
      kind: 'date',
      value: {
        year: 2026,
        month: 1,
        day: 2,
        hour: 0,
        minute: 0,
        second: 0,
        millisecond: 0,
      },
    });
    const written = await doc.write();
    expect(await (await OpcPackage.open(written)).check()).toEqual([]);
    const reread = await SpreadsheetDocument.open(
      await OpcPackage.open(written),
    );
    expect(reread.sheets.map((s) => s.entry.name)).toEqual([
      'Report',
      '빈 시트',
    ]);
    expect(reread.sheet('Report')!.worksheet!.cell(2, 2)!.value).toEqual({
      kind: 'formula',
      formula: 'B1*2',
      result: { kind: 'number', value: 3 },
    });
    if (hasOpenpyxl) {
      expect(
        openpyxlRead(written, [
          'Report!A1',
          'Report!B1',
          'Report!A2',
          'Report!B2',
          'Report!A3',
        ]),
      ).toEqual({
        'Report!A1': ["'name'", 'General'],
        'Report!B1': ['1.5', 'General'],
        'Report!A2': ['True', 'General'],
        'Report!B2': ["'=B1*2'", 'General'],
        'Report!A3': ['datetime.datetime(2026, 1, 2, 0, 0)', 'mm-dd-yy'],
      });
    }
  });

  it('rejects invalid sheet names', async () => {
    const doc = SpreadsheetDocument.create();
    doc.addSheet('Data');
    expect(() => doc.addSheet('data')).toThrow(/already exists/);
    expect(() => doc.addSheet('a'.repeat(32))).toThrow(/31 characters/);
    expect(() => doc.addSheet('a/b')).toThrow(/contains/);
    expect(() => doc.addSheet("'quoted'")).toThrow(/apostrophe/);
    expect(() => doc.addSheet('History')).toThrow(/reserved/);
    await expect(SpreadsheetDocument.create().write()).rejects.toThrow(
      /at least one sheet/,
    );
    expect(formatAddress({ row: 1, col: 1 })).toBe('A1');
  });
});
