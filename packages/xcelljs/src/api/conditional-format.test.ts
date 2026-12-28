import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { ConditionalFormats } from '../codec/conditional-formats';
import { Spelling } from '../codec/namespace';
import { StylesPart } from '../codec/styles';
import { OpcPackage } from '../opc';
import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError, XmlError } from '../util/errors';
import { TIME_PERIODS, readConditionalFormats } from './conditional-format';
import { WorkbookReader } from './stream-reader';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

const red = { rgb: 'FFFF0000' };
const bold = { font: { bold: true } };

async function sheetXml(bytes: Uint8Array, n = 1): Promise<string> {
  return utf8Decode(
    await (await OpcPackage.open(bytes)).read(`/xl/worksheets/sheet${n}.xml`),
  );
}

describe('conditional formatting API', () => {
  it('stores formulas as Excel does and shows them as Excel shows them', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addConditionalFormat('A1:A9', [
      {
        type: 'expression',
        formula: 'ISFORMULA(A1)',
        style: { font: { bold: true } },
      },
      {
        type: 'cellIs',
        operator: 'between',
        formula1: 'STDEV.S($B:$B)',
        formula2: 9,
        style: { font: { bold: true } },
      },
    ]);
    const [expression, cellIs] = ws.conditionalFormats;
    expect(expression!.formula).toBe('ISFORMULA(A1)');
    expect(cellIs!.formula1).toBe('STDEV.S($B:$B)');
    const rules =
      wb.document.sheets[0]!.worksheet!.conditionalFormats.list()[0]!.rules;
    expect(rules.map((r) => r.formulas)).toEqual([
      ['_xlfn.ISFORMULA(A1)'],
      ['_xlfn.STDEV.S($B:$B)', '9'],
    ]);
  });

  it('adds every kind of rule and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addConditionalFormat('A1:A9', [
      {
        type: 'cellIs',
        operator: 'between',
        formula1: 1,
        formula2: '=$Z$1',
        style: {
          fill: {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { rgb: '#ffc7ce' },
          },
        },
        stopIfTrue: true,
      },
      {
        type: 'expression',
        formula: 'MOD(A1,2)=0',
        style: { font: { italic: true, color: red } },
      },
      { type: 'containsText', text: 'a"b', style: bold },
      { type: 'notContainsText', text: 'x', style: bold },
      { type: 'beginsWith', text: '시작', style: bold },
      { type: 'endsWith', text: 'end', style: { numberFormat: '0.0' } },
      {
        type: 'containsBlanks',
        style: { border: { bottom: { style: 'thin' } } },
      },
      { type: 'notContainsBlanks', style: bold },
      { type: 'containsErrors', style: bold },
      { type: 'notContainsErrors', style: bold },
      { type: 'duplicateValues', style: bold },
      { type: 'uniqueValues', style: bold },
      { type: 'top10', rank: 10, percent: true, bottom: true, style: bold },
      {
        type: 'aboveAverage',
        below: true,
        equal: true,
        stdDev: 1,
        style: bold,
      },
      {
        type: 'aboveAverage',
        style: { font: { underline: 'double', strike: true } },
      },
    ]);
    ws.addConditionalFormat('B1:B9', {
      type: 'colorScale',
      colors: [red, { theme: 5 }, red],
    });
    ws.addConditionalFormat('C1:C9', {
      type: 'dataBar',
      color: { rgb: '638ec6' },
      thresholds: [
        { type: 'num', value: 0 },
        { type: 'percentile', value: 90 },
      ],
      showValue: false,
    });
    ws.addConditionalFormat('D1:D9', {
      type: 'iconSet',
      iconSet: '4Rating',
      reverse: true,
      showValue: false,
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'num', value: 2, gte: false },
        { type: 'formula', value: '$Z$2' },
        { type: 'percentile', value: 90 },
      ],
    });
    ws.addConditionalFormat('E1:E9', { type: 'iconSet', iconSet: '5Quarters' });
    const bytes = await wb.write();
    const xml = await sheetXml(bytes);
    expect(xml).toContain('<formula>NOT(ISERROR(SEARCH("a""b",A1)))</formula>');
    expect(xml).toContain(
      'operator="notContains" text="x"><formula>ISERROR(SEARCH("x",A1))</formula>',
    );
    expect(xml).toContain('<formula>LEFT(A1,2)="시작"</formula>');
    expect(xml).toContain('<formula>RIGHT(A1,3)="end"</formula>');
    expect(xml).toContain('<formula>LEN(TRIM(A1))=0</formula>');
    expect(xml).toContain('<formula>NOT(ISERROR(A1))</formula>');
    const back = (await Workbook.read(bytes)).sheet('S')!;
    const entries = back.conditionalFormats;
    expect(entries.map((e) => e.priority)).toEqual(
      Array.from({ length: 19 }, (_, i) => i + 1),
    );
    // Rules added in one call share the `<conditionalFormatting>` they
    // were written to, and the ranges are that element's; a later call
    // writes its own.
    expect(entries.map((e) => e.element)).toEqual([
      ...Array.from({ length: 15 }, () => 0),
      1,
      2,
      3,
      4,
    ]);
    expect(entries[0]).toEqual({
      ranges: ['A1:A9'],
      element: 0,
      priority: 1,
      stopIfTrue: true,
      type: 'cellIs',
      operator: 'between',
      formula1: '1',
      formula2: '$Z$1',
      style: {
        fill: {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { rgb: 'FFFFC7CE' },
        },
      },
    });
    expect(entries[2]).toMatchObject({
      type: 'containsText',
      text: 'a"b',
      style: bold,
    });
    expect(entries[5]!.style).toEqual({ numberFormat: '0.0' });
    expect(entries[12]).toMatchObject({
      type: 'top10',
      rank: 10,
      percent: true,
      bottom: true,
    });
    expect(entries[13]).toMatchObject({
      type: 'aboveAverage',
      below: true,
      equal: true,
      stdDev: 1,
    });
    expect(entries[14]).toMatchObject({
      type: 'aboveAverage',
      below: false,
      equal: false,
    });
    expect(entries[15]).toMatchObject({
      type: 'colorScale',
      colors: [red, { theme: 5 }, red],
      thresholds: [
        { type: 'min' },
        { type: 'percentile', value: '50' },
        { type: 'max' },
      ],
    });
    expect(entries[16]).toMatchObject({
      type: 'dataBar',
      color: { rgb: 'FF638EC6' },
      showValue: false,
      thresholds: [
        { type: 'num', value: '0' },
        { type: 'percentile', value: '90' },
      ],
    });
    expect(entries[17]).toMatchObject({
      type: 'iconSet',
      iconSet: '4Rating',
      reverse: true,
      showValue: false,
      thresholds: [
        { type: 'percent', value: '0' },
        { type: 'num', value: '2', gte: false },
        { type: 'formula', value: '$Z$2' },
        { type: 'percentile', value: '90' },
      ],
    });
    expect(entries[18]).toMatchObject({
      iconSet: '5Quarters',
      thresholds: [0, 20, 40, 60, 80].map((v) => ({
        type: 'percent',
        value: String(v),
      })),
    });
  });

  it('refuses invalid rules before changing anything', () => {
    const ws = new Workbook().addSheet('S');
    const bad: [unknown, RegExp | (new (message: string) => Error)][] = [
      [null, TypeError],
      [{ type: 'sparkle' }, /unknown conditional format type/],
      [{ type: 'colorScale', colors: [red] }, /two or three colors/],
      [
        {
          type: 'colorScale',
          colors: [red, red],
          thresholds: [{ type: 'min' }],
        },
        /takes 2 thresholds/,
      ],
      [
        {
          type: 'colorScale',
          colors: [red, red],
          thresholds: [{ type: 'min' }, { type: 'odd' }],
        },
        /type must be one of/,
      ],
      [
        {
          type: 'colorScale',
          colors: [red, red],
          thresholds: [{ type: 'min', value: 1 }, { type: 'max' }],
        },
        /min threshold takes no value/,
      ],
      [
        {
          type: 'colorScale',
          colors: [red, red],
          thresholds: [{ type: 'num' }, { type: 'max' }],
        },
        /num threshold needs a value/,
      ],
      [
        {
          type: 'colorScale',
          colors: [red, red],
          thresholds: [{ type: 'num', value: 1, gte: 1 }, { type: 'max' }],
        },
        TypeError,
      ],
      [{ type: 'colorScale', colors: [{ rgb: 'nope' }, red] }, XcellError],
      [{ type: 'dataBar' }, /needs a color/],
      [{ type: 'dataBar', color: red, showValue: 1 }, TypeError],
      [{ type: 'dataBar', color: { tint: 2 } }, /color.tint/],
      [
        { type: 'colorScale', colors: [red, { theme: -1 }] },
        /colors\[1\].theme/,
      ],
      // `3Stars` is Excel 2010's and taken now; no set is called this.
      [{ type: 'iconSet', iconSet: '9Moons' }, /iconSet must be one of/],
      [
        { type: 'iconSet', iconSet: '3Arrows', thresholds: [{ type: 'min' }] },
        /takes 3 thresholds/,
      ],
      [{ type: 'iconSet', iconSet: '3Arrows', reverse: 'yes' }, TypeError],
      [
        { type: 'cellIs', operator: 'equal', formula1: 1, style: null },
        /needs a style/,
      ],
      [
        { type: 'cellIs', operator: 'equal', formula1: 1, style: {} },
        /needs a font, fill, border/,
      ],
      [
        {
          type: 'cellIs',
          operator: 'equal',
          formula1: 1,
          style: bold,
          stopIfTrue: 1,
        },
        TypeError,
      ],
      [
        { type: 'cellIs', operator: 'about', formula1: 1, style: bold },
        /operator must be one of/,
      ],
      [
        { type: 'cellIs', operator: 'between', formula1: 1, style: bold },
        /needs formula2/,
      ],
      [
        {
          type: 'cellIs',
          operator: 'equal',
          formula1: 1,
          formula2: 2,
          style: bold,
        },
        /formula2 is only/,
      ],
      [
        { type: 'cellIs', operator: 'equal', formula1: NaN, style: bold },
        /finite/,
      ],
      [
        { type: 'cellIs', operator: 'equal', formula1: true, style: bold },
        TypeError,
      ],
      [
        { type: 'cellIs', operator: 'equal', formula1: '=', style: bold },
        /is empty/,
      ],
      [{ type: 'expression', formula: 'A1="\u0001"', style: bold }, XmlError],
      [{ type: 'containsText', text: '', style: bold }, TypeError],
      [{ type: 'containsText', text: '￾', style: bold }, XmlError],
      [
        { type: 'top10', rank: 0, style: bold },
        /rank must be an integer from 1 to 1000/,
      ],
      [
        { type: 'top10', rank: 101, percent: true, style: bold },
        /from 1 to 100/,
      ],
      [{ type: 'top10', rank: 1, bottom: 'yes', style: bold }, TypeError],
      [
        { type: 'aboveAverage', stdDev: 4, style: bold },
        /stdDev must be 1, 2 or 3/,
      ],
      [{ type: 'aboveAverage', stdDev: 1.5, style: bold }, /stdDev/],
      [
        // A size is taken now; a field no font has is not.
        { type: 'duplicateValues', style: { font: { nope: 1 } } },
        /font takes only/,
      ],
      [
        { type: 'duplicateValues', style: { font: { size: 'big' } } },
        /font.size/,
      ],
      [
        { type: 'duplicateValues', style: { font: { bold: 'yes' } } },
        /font.bold/,
      ],
      [
        {
          type: 'duplicateValues',
          style: { border: { bottom: { style: 'superthick' } } },
        },
        /border.bottom.style/,
      ],
      [
        {
          type: 'duplicateValues',
          style: { fill: { type: 'pattern', pattern: 'sparkly' } },
        },
        /fill.pattern/,
      ],
      [
        {
          type: 'duplicateValues',
          style: { border: { top: { style: 'thin', color: { rgb: 'nope' } } } },
        },
        XcellError,
      ],
      [
        { type: 'duplicateValues', style: { font: { underline: 'triple' } } },
        /underline must be/,
      ],
      [
        // A gradient is taken now, but it is checked as a cell's is.
        {
          type: 'duplicateValues',
          style: { fill: { type: 'gradient', xml: '' } },
        },
        /stops/,
      ],
      [{ type: 'duplicateValues', style: { numberFormat: 5 } }, /numberFormat/],
      [
        { type: 'duplicateValues', style: { numberFormat: '\u0002' } },
        /numberFormat/,
      ],
    ];
    for (const [rule, error] of bad)
      expect(() => ws.addConditionalFormat('A1:A9', rule as never)).toThrow(
        error,
      );
    expect(() => ws.addConditionalFormat('A1', [])).toThrow(
      /no conditional format/,
    );
    // A valid rule before an invalid one is not added either.
    expect(() =>
      ws.addConditionalFormat('A1', [
        { type: 'duplicateValues', style: bold },
        { type: 'sparkle' } as never,
      ]),
    ).toThrow(/unknown/);
    expect(ws.conditionalFormats).toEqual([]);
  });

  it('refuses a rule when the sheet has no numbers left to give', async () => {
    // A rule's number is written as an `xsd:int`, so 2147483647 is the
    // last one a sheet can give out.
    const base = new Workbook();
    base.addSheet('S').cell(1, 1).value = 1;
    const pkg = await OpcPackage.open(await base.write());
    const part = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '</sheetData>',
          '</sheetData><conditionalFormatting sqref="Z1">' +
            '<cfRule type="duplicateValues" priority="2147483646"/>' +
            '</conditionalFormatting>',
        ),
      ),
      pkg.contentTypeOf(part)!,
    );
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    const rule = { type: 'duplicateValues', style: bold } as const;
    // Two rules want two numbers and only one is left: neither is
    // added, and no style is interned for them.
    const styles = utf8Decode(await pkg.read('/xl/styles.xml'));
    expect(() => ws.addConditionalFormat('A1:A9', [rule, rule])).toThrow(
      /no rule numbers left for 2 conditional formats/,
    );
    expect(ws.conditionalFormats).toHaveLength(1);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await wb.write())).read('/xl/styles.xml'),
      ),
    ).toBe(styles);
    // The last number goes to a rule added on its own, and then there
    // are none left at all.
    ws.addConditionalFormat('A1:A9', rule);
    expect(ws.conditionalFormats.map((one) => one.priority)).toEqual([
      2147483646, 2147483647,
    ]);
    expect(() => ws.addConditionalFormat('A1:A9', rule)).toThrow(
      /no rule numbers left for a conditional format/,
    );
  });

  it('anchors generated formulas at the corner of all the ranges, as Excel does', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addConditionalFormat(['D4:D6', 'B2:B3'], {
      type: 'containsBlanks',
      style: bold,
    });
    // The corner (B1) need not be a cell of any range.
    ws.addConditionalFormat(['B4:B5', 'D1:D3'], {
      type: 'beginsWith',
      text: 'x',
      style: bold,
    });
    const xml = await sheetXml(await wb.write());
    expect(xml).toContain('<formula>LEN(TRIM(B2))=0</formula>');
    expect(xml).toContain('<formula>LEFT(B1,1)="x"</formula>');
    ws.removeConditionalFormat('A1:Z99');
    ws.addConditionalFormat(['B2:B9', 'C3'], {
      type: 'containsErrors',
      style: bold,
    });
    ws.addConditionalFormat(['C3:C9', 'A1:A2'], {
      type: 'duplicateValues',
      style: bold,
    });
    expect(ws.conditionalFormats).toHaveLength(2);
    expect(() => ws.removeConditionalFormat('B2')).toThrow(
      /relative to their top-left/,
    );
    expect(ws.removeConditionalFormat('B5')).toBe(true);
    expect(ws.removeConditionalFormat('A1:Z99')).toBe(true);
    expect(ws.conditionalFormats).toEqual([]);
  });

  it('paints a stretch of time with the formula Excel writes for it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (const period of TIME_PERIODS)
      ws.addConditionalFormat('B2:B9', {
        type: 'timePeriod',
        timePeriod: period,
        style: bold,
      });
    // What Excel writes beside each stretch of time, reading the first
    // cell of the range; ExcelJS 4.4.0 writes the same (measured,
    // 2026-12-01).
    const xml = await sheetXml(await wb.write());
    for (const [period, formula] of [
      ['yesterday', 'FLOOR(B2,1)=TODAY()-1'],
      ['today', 'FLOOR(B2,1)=TODAY()'],
      ['tomorrow', 'FLOOR(B2,1)=TODAY()+1'],
      ['last7Days', 'AND(TODAY()-FLOOR(B2,1)&lt;=6,FLOOR(B2,1)&lt;=TODAY())'],
      [
        'lastWeek',
        'AND(TODAY()-ROUNDDOWN(B2,0)&gt;=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(B2,0)&lt;(WEEKDAY(TODAY())+7))',
      ],
      [
        'thisWeek',
        'AND(TODAY()-ROUNDDOWN(B2,0)&lt;=WEEKDAY(TODAY())-1,ROUNDDOWN(B2,0)-TODAY()&lt;=7-WEEKDAY(TODAY()))',
      ],
      [
        'nextWeek',
        'AND(ROUNDDOWN(B2,0)-TODAY()&gt;(7-WEEKDAY(TODAY())),ROUNDDOWN(B2,0)-TODAY()&lt;(15-WEEKDAY(TODAY())))',
      ],
      [
        'lastMonth',
        'AND(MONTH(B2)=MONTH(EDATE(TODAY(),0-1)),YEAR(B2)=YEAR(EDATE(TODAY(),0-1)))',
      ],
      ['thisMonth', 'AND(MONTH(B2)=MONTH(TODAY()),YEAR(B2)=YEAR(TODAY()))'],
      [
        'nextMonth',
        'AND(MONTH(B2)=MONTH(EDATE(TODAY(),0+1)),YEAR(B2)=YEAR(EDATE(TODAY(),0+1)))',
      ],
    ])
      expect(xml).toContain(
        `timePeriod="${period!}"><formula>${formula!}</formula>`,
      );
    // A rule may say what to work out itself, and the name of the
    // stretch of time is still checked.
    ws.addConditionalFormat('C1', {
      type: 'timePeriod',
      timePeriod: 'today',
      formula: '=MONTH(C1)=1',
      style: bold,
    });
    expect(
      ws.conditionalFormats[ws.conditionalFormats.length - 1],
    ).toMatchObject({
      type: 'timePeriod',
      timePeriod: 'today',
      formula: 'MONTH(C1)=1',
    });
    expect(() =>
      ws.addConditionalFormat('C2', {
        type: 'timePeriod',
        timePeriod: 'whenever' as never,
        style: bold,
      }),
    ).toThrow(/timePeriod must be one of yesterday, today/);

    // Ranges that do not touch: the formula reads the corner of them
    // all, as every other generated formula here does, whichever
    // order they are given in. ExcelJS reads the first range's
    // top-left instead (`D2`, then `B6` when they are turned around);
    // Excel paints the same four cells either way, since it goes by
    // the name of the stretch of time (16.115.2 measured,
    // 2026-12-01).
    const apart = new Workbook();
    const sheet = apart.addSheet('S');
    sheet.addConditionalFormat(['D2:D3', 'B6:B7'], {
      type: 'timePeriod',
      timePeriod: 'today',
      style: bold,
    });
    sheet.addConditionalFormat(['B6:B7', 'D2:D3'], {
      type: 'timePeriod',
      timePeriod: 'today',
      style: bold,
    });
    const text = await sheetXml(await apart.write());
    expect(
      [...text.matchAll(/<formula>([^<]*)<\/formula>/g)].map((one) => one[1]),
    ).toEqual(['FLOOR(B2,1)=TODAY()', 'FLOOR(B2,1)=TODAY()']);
  });

  it('counts the numbers an Excel 2010 rule holds, wherever it is', async () => {
    // A rule of the `<extLst>` is numbered from the same counter, and
    // one under a compatibility wrapper is one of the sheet's rules.
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const base = new Workbook();
    base.addSheet('S').cell(1, 1).value = 1;
    const pkg = await OpcPackage.open(await base.write());
    const part = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '</worksheet>',
          `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
            '<x14:conditionalFormattings>' +
            `<x14:conditionalFormatting xmlns:xm="${XM}" xmlns:mc="${MC}">` +
            '<mc:AlternateContent><mc:Choice Requires="x14">' +
            '<x14:cfRule type="dataBar" priority="2147483646">' +
            '<x14:dataBar minLength="0" maxLength="100">' +
            '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>' +
            '<x14:negativeFillColor rgb="FFFF0000"/>' +
            '</x14:dataBar></x14:cfRule>' +
            '</mc:Choice></mc:AlternateContent><xm:sqref>Z1</xm:sqref>' +
            '</x14:conditionalFormatting></x14:conditionalFormattings>' +
            '</ext></extLst></worksheet>',
        ),
      ),
      pkg.contentTypeOf(part)!,
    );
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    const rule = { type: 'duplicateValues', style: bold } as const;
    // Two rules want two numbers and only one is left: neither is
    // added, and no style is interned for them.
    const styles = utf8Decode(await pkg.read('/xl/styles.xml'));
    expect(() => ws.addConditionalFormat('A1:A9', [rule, rule])).toThrow(
      /no rule numbers left for 2 conditional formats/,
    );
    expect(ws.conditionalFormats).toEqual([]);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await wb.write())).read('/xl/styles.xml'),
      ),
    ).toBe(styles);
    // The last number goes to a rule added on its own, and then there
    // are none left at all.
    ws.addConditionalFormat('A1:A9', rule);
    expect(ws.conditionalFormats.map((one) => one.priority)).toEqual([
      2147483647,
    ]);
    expect(() => ws.addConditionalFormat('A1:A9', rule)).toThrow(
      /no rule numbers left for a conditional format/,
    );
  });

  it('removes a whole element by its place, leaving the others', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (const range of ['A1:A9', 'B1:B9', 'A1:A9'])
      ws.addConditionalFormat(range, { type: 'duplicateValues', style: bold });
    const before = await wb.write();
    // Nothing named changes nothing: the file is written as it was.
    expect(ws.removeConditionalFormats([])).toBe(false);
    expect(await wb.write()).toEqual(before);
    // A number no element has is refused, and nothing goes.
    expect(() => ws.removeConditionalFormats([1, 3])).toThrow(
      /this sheet has no conditional formatting 3: it has 3/,
    );
    expect(ws.conditionalFormats).toHaveLength(3);
    // The cells are not touched, so the third element over A1:A9 stays.
    expect(ws.removeConditionalFormats([0])).toBe(true);
    expect(ws.conditionalFormats.map((one) => one.ranges)).toEqual([
      ['B1:B9'],
      ['A1:A9'],
    ]);
    const xml = await sheetXml(await wb.write());
    expect(xml.match(/<conditionalFormatting /g)).toHaveLength(2);
  });

  it('takes the Excel 2010 half of an element away with it', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const base = new Workbook();
    base.addSheet('S').cell(1, 1).value = 1;
    const pkg = await OpcPackage.open(await base.write());
    const part = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '</worksheet>',
          '<conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1">' +
            '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>' +
            `<extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">` +
            '<x14:id>{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>' +
            `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
            `<x14:conditionalFormatting xmlns:xm="${XM}">` +
            '<x14:cfRule type="dataBar" priority="2" id="{1}"/><xm:sqref>A1:A9</xm:sqref>' +
            '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
        ),
      ),
      pkg.contentTypeOf(part)!,
    );
    const wb = await Workbook.read(await pkg.write());
    const ws = wb.sheets[0]!;
    expect(ws.removeConditionalFormats([0])).toBe(true);
    const xml = await sheetXml(await wb.write());
    // The rule written beside it goes too — one left behind would draw
    // the bar the removal took away.
    expect(xml).not.toContain('x14:cfRule');
    expect(xml).not.toContain('<conditionalFormatting ');
  });

  it('edits each element of a file on its own', async () => {
    const original = readFileSync(
      new URL(
        '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
        import.meta.url,
      ),
    );
    const wb = await Workbook.read(original);
    const ws = wb.sheets[0]!;
    expect(ws.conditionalFormats).toMatchObject([
      { ranges: ['B2:D4'], type: 'colorScale', priority: 1 },
    ]);
    ws.addConditionalFormat('F1:F5', { type: 'duplicateValues', style: bold });
    ws.removeConditionalFormat('B2:D2');
    const xml = await sheetXml(await wb.write());
    expect(xml).toContain(
      '<conditionalFormatting sqref="B3:D4"><cfRule type="colorScale" priority="1">',
    );
    expect(xml).toMatch(
      /<\/conditionalFormatting><conditionalFormatting sqref="F1:F5"><cfRule type="duplicateValues" dxfId="0" priority="2"\/><\/conditionalFormatting><dataValidations/,
    );
  });

  it('reads rules a file left incomplete with defaults', () => {
    const rules = [
      '<cfRule type="cellIs" priority="1"/>',
      '<cfRule type="expression" priority="2"/>',
      '<cfRule type="beginsWith" priority="3"/>',
      '<cfRule type="top10" priority="4"/>',
      '<cfRule type="colorScale" priority="5"/>',
      '<cfRule type="dataBar" priority="6"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar></cfRule>',
      '<cfRule type="dataBar" priority="7"/>',
      '<cfRule type="iconSet" priority="8"><iconSet/></cfRule>',
      '<cfRule type="iconSet" priority="9"/>',
      '<cfRule type="timePeriod" priority="10" timePeriod="today"/>',
      '<cfRule type="timePeriod" priority="11" timePeriod="today"><formula>F</formula></cfRule>',
      '<cfRule type="duplicateValues" priority="12" dxfId="7"/>',
    ];
    const table = new ConditionalFormats(
      [
        `<conditionalFormatting sqref="A1">${rules.join('')}</conditionalFormatting>`,
      ],
      Spelling.DEFAULT,
      () => undefined,
    );
    const entries = readConditionalFormats(table, StylesPart.create());
    const strip = ({
      ranges: _r,
      element: _e,
      priority: _p,
      stopIfTrue: _s,
      ...rest
    }: Record<string, unknown>) => rest;
    expect(entries.map(strip)).toEqual([
      { type: 'cellIs', operator: 'between' },
      { type: 'expression', formula: '' },
      { type: 'beginsWith', text: '' },
      { type: 'top10', rank: 10, percent: false, bottom: false },
      { type: 'colorScale', colors: [], thresholds: [] },
      {
        type: 'dataBar',
        thresholds: [{ type: 'min' }, { type: 'max' }],
        showValue: true,
      },
      { type: 'dataBar', thresholds: [], showValue: true },
      {
        type: 'iconSet',
        iconSet: '3TrafficLights1',
        thresholds: [],
        showValue: true,
        reverse: false,
      },
      {
        type: 'iconSet',
        iconSet: undefined,
        thresholds: [],
        showValue: true,
        reverse: false,
      },
      { type: 'timePeriod', timePeriod: 'today', formula: '' },
      { type: 'timePeriod', timePeriod: 'today', formula: 'F' },
      { type: 'duplicateValues' }, // its format is missing: no style
    ]);
  });

  it('keeps its own copies of rules', () => {
    const ws = new Workbook().addSheet('S');
    const color = { rgb: 'FF638EC6' };
    const style = { font: { bold: true, color: { theme: 1 } } };
    ws.addConditionalFormat('A1:A9', { type: 'dataBar', color });
    ws.addConditionalFormat('B1:B9', { type: 'duplicateValues', style });
    (color as { rgb: string }).rgb = 'FF000000';
    (style.font.color as { theme: number }).theme = 9;
    const [bar, dup] = ws.conditionalFormats;
    expect(bar!.color).toEqual({ rgb: 'FF638EC6' });
    expect(dup!.style).toEqual({ font: { bold: true, color: { theme: 1 } } });
    (bar!.color as { rgb: string }).rgb = 'FFFFFFFF';
    (bar!.thresholds as unknown[]).length = 0;
    expect(ws.conditionalFormats[0]).toMatchObject({
      color: { rgb: 'FF638EC6' },
      thresholds: [{ type: 'min' }, { type: 'max' }],
    });
  });

  it('takes default data bar ends and either fill color', () => {
    const ws = new Workbook().addSheet('S');
    ws.addConditionalFormat('C1:C9', {
      type: 'duplicateValues',
      style: {
        border: {
          top: { style: 'thin', color: { rgb: '#0070c0' } },
          bottom: { style: 'thin' },
        },
      },
    });
    expect(ws.conditionalFormats[0]!.style).toEqual({
      border: {
        top: { style: 'thin', color: { rgb: 'FF0070C0' } },
        bottom: { style: 'thin' },
      },
    });
    ws.removeConditionalFormat('C1:C9');
    ws.addConditionalFormat('A1:A9', { type: 'dataBar', color: red });
    ws.addConditionalFormat('B1:B9', {
      type: 'duplicateValues',
      style: {
        fill: {
          type: 'pattern',
          pattern: 'lightGrid',
          bgColor: { rgb: '00ff00' },
        },
      },
    });
    expect(ws.conditionalFormats).toMatchObject([
      {
        type: 'dataBar',
        thresholds: [{ type: 'min' }, { type: 'max' }],
        showValue: true,
      },
      {
        style: { fill: { pattern: 'lightGrid', bgColor: { rgb: 'FF00FF00' } } },
      },
    ]);
  });

  it('writes only the edits a removal needs, and drops a new element removed again', async () => {
    const original = readFileSync(
      new URL(
        '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
        import.meta.url,
      ),
    );
    const wb = await Workbook.read(original);
    const ws = wb.sheets[0]!;
    ws.addConditionalFormat('H1:H5', { type: 'duplicateValues', style: bold });
    ws.removeConditionalFormat('H1:H5');
    ws.removeConditionalFormat('B2:D4');
    const xml = await sheetXml(await wb.write());
    expect(xml).not.toContain('conditionalFormatting');
    expect(xml).toContain('<dataValidations');
  });

  it('streams rules and reads them with the sheet info', async () => {
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        for (let row = 1; row <= 10; row++) await ws.addRow([row]);
        ws.addConditionalFormat('A1:A10', {
          type: 'top10',
          rank: 3,
          style: bold,
        });
        await ws.commit();
        expect(() =>
          ws.addConditionalFormat('A1', {
            type: 'duplicateValues',
            style: bold,
          }),
        ).toThrow(/already committed/);
        await writer.close();
      })(),
    ]);
    const reader = await WorkbookReader.open(bytes);
    expect((await reader.sheets[0]!.info()).conditionalFormats).toMatchObject([
      { ranges: ['A1:A10'], type: 'top10', rank: 3, style: bold },
    ]);
  });
});

describe('the Excel 2010 conditional formats of a sheet', () => {
  it('says the cells of the ones no rule of the sheet twins', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'A1>1',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    // An icon set of its own icons, which Excel 2007 cannot spell: it is
    // written in the sheet's `<extLst>` alone, with no rule beside it.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
            '<x14:conditionalFormattings>' +
            `<x14:conditionalFormatting xmlns:xm="${XM}">` +
            '<x14:cfRule type="iconSet" priority="2" id="{1}"/>' +
            '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>' +
            '</x14:conditionalFormattings></ext></extLst></worksheet>',
        ),
      ),
    );
    const read = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(read.extendedConditionalFormats).toEqual([
      {
        ranges: 'C1:C9',
        rules: [{ type: 'iconSet', id: '{1}', priority: 2, cfvo: [] }],
      },
    ]);
    // The rule of the sheet itself is read as usual.
    expect(read.conditionalFormats.map((rule) => rule.type)).toEqual([
      'expression',
    ]);
    // A sheet with none says so.
    expect(ws.extendedConditionalFormats).toEqual([]);
  });

  /**
   * A sheet with a rule of its own over A1:A3 and, in its `<extLst>`,
   * `count` Excel 2010 formats of their own — the shape Excel writes for
   * an icon set Excel 2007 cannot spell.
   */
  const withExtended = async (
    count: number,
    rule: (at: number) => string = (at) =>
      `<x14:cfRule type="iconSet" priority="${at + 2}" id="{${at + 1}}"/>`,
    patch: (xml: string) => string = (one) => one,
  ) => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'A1>1',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const each = [...Array.from({ length: count }).keys()].map(
      (at) =>
        `<x14:conditionalFormatting xmlns:xm="${XM}">${rule(at)}` +
        `<xm:sqref>${String.fromCodePoint(67 + at)}1:${String.fromCodePoint(67 + at)}9</xm:sqref>` +
        '</x14:conditionalFormatting>',
    );
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        patch(
          xml.replace(
            '</worksheet>',
            `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
              `<x14:conditionalFormattings>${each.join('')}` +
              '</x14:conditionalFormattings></ext></extLst></worksheet>',
          ),
        ),
      ),
    );
    return await Workbook.read(await pkg.write());
  };

  it('takes one of its own off by its place, and leaves the rest', async () => {
    const wb = await withExtended(2);
    const ws = wb.sheet('S')!;
    expect(ws.extendedConditionalFormats.map((one) => one.ranges)).toEqual([
      'C1:C9',
      'D1:D9',
    ]);
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    expect(ws.extendedConditionalFormats.map((one) => one.ranges)).toEqual([
      'D1:D9',
    ]);
    // The sheet's own rule is untouched.
    expect(ws.conditionalFormats.map((rule) => rule.type)).toEqual([
      'expression',
    ]);
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.extendedConditionalFormats.map((one) => one.ranges)).toEqual([
      'D1:D9',
    ]);
  });

  it('takes an element and one of its own off in the one call', async () => {
    const wb = await withExtended(1);
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([0], [0])).toBe(true);
    expect(ws.conditionalFormats).toEqual([]);
    expect(ws.extendedConditionalFormats).toEqual([]);
    // Neither half is left in the file.
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).not.toContain('conditionalFormatting');
    expect(written).not.toContain('extLst');
  });

  it('turns down a place no Excel 2010 format of its own has', async () => {
    const wb = await withExtended(1);
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [1])).toThrow(
      /no Excel 2010 conditional format \(x14\) 1: it has 1/u,
    );
    // A sheet with no `<extLst>` at all counts none.
    const bare = new Workbook().addSheet('S');
    expect(() => bare.removeConditionalFormats([], [0])).toThrow(/it has 0/u);
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('turns one down that says what the shape does not account for', async () => {
    // An element of markup xcelljs does not model, inside the rule.
    // Taking the format would throw it away unseen, and the `<extLst>`
    // is written back as it stands, so nothing else would say it.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<xm:sqref>',
        '<x14:future xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/><xm:sqref>',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('keeps taking the shapes Excel and ExcelJS really write', async () => {
    // The guard above must not turn down the ordinary markup: every
    // child a data bar and an icon set of its own icons may carry.
    const rule =
      '<x14:cfRule type="dataBar" priority="2" id="{1}"><x14:dataBar>' +
      '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>' +
      '<x14:fillColor rgb="FF638EC6"/><x14:borderColor rgb="FF638EC6"/>' +
      '<x14:negativeFillColor rgb="FFFF0000"/>' +
      '<x14:negativeBorderColor rgb="FFFF0000"/>' +
      '<x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>' +
      '<x14:cfRule type="iconSet" priority="3" id="{2}"><x14:iconSet iconSet="3Stars">' +
      '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
      '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>' +
      '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
      '<x14:cfIcon iconSet="3Symbols" iconId="0"/>' +
      '</x14:iconSet></x14:cfRule>' +
      // What Excel writes for a rule Excel 2007 cannot spell, such as
      // one reading another sheet: an ordinary differential format of
      // the main namespace sits inside `<x14:dxf>`.
      '<x14:cfRule type="expression" priority="4" id="{3}">' +
      '<xm:f>Sheet2!A1&gt;1</xm:f><x14:dxf><font><b/></font>' +
      '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>' +
      '<border><left/></border><numFmt numFmtId="164" formatCode="0.00"/>' +
      '</x14:dxf></x14:cfRule>';
    const wb = await withExtended(1, () => rule);
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    expect(ws.extendedConditionalFormats).toEqual([]);
  });

  it('turns down the last format where its wrapper holds something else', async () => {
    // Taking the last one empties the `<x14:conditionalFormattings>`,
    // and Excel does not keep an empty one: a file written that way,
    // with only a comment left in it, came back changed (16.115.2,
    // measured 2026-12-17) where the same file with the format still
    // in it came back untouched. So the comment cannot be kept, and
    // must not be thrown away either: the removal is refused.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings><!--kept-->',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /would take with it what the sheet keeps beside it/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('takes the last format where its wrapper holds only space', async () => {
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings>\n  ',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).not.toContain('extLst');
  });

  it('takes one of two where the wrapper holds something else', async () => {
    // Only the **last** one empties the wrapper, so this one goes.
    const wb = await withExtended(2, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings><!--kept-->',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    expect(ws.extendedConditionalFormats).toHaveLength(1);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('<!--kept-->');
  });

  it('turns down a rule carrying an attribute of another vocabulary', async () => {
    // OOXML is widened by **qualified** attributes under `mc:Ignorable`;
    // every attribute of the schema itself is written unqualified. One
    // here says something the model does not hold, so the rule cannot
    // be thrown away without saying so.
    const wb = await withExtended(
      1,
      () =>
        '<x14:cfRule xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
        'xmlns:z="http://example.com/keep" mc:Ignorable="z" z:keep="42" ' +
        'type="iconSet" priority="2" id="{1}"/>',
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('turns down one on the element between them', async () => {
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormatting ',
        '<x14:conditionalFormatting xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
          'xmlns:z="http://example.com/keep" mc:Ignorable="z" z:keep="42" ',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /holds elements xcelljs does not model/u,
    );
  });

  it('turns down a row delete that would take one holding such markup', async () => {
    // The edit takes the format away whole, so everything it holds goes
    // with it; moving one writes the element again as it stands, and
    // keeps it.
    const wb = await withExtended(
      1,
      () =>
        '<x14:cfRule type="iconSet" priority="2" id="{1}"><x14:future/></x14:cfRule>',
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.deleteRows(1, 9)).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
    // Moved rather than taken, it goes through and keeps what it holds.
    ws.insertRows(1, 1);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('x14:future');
  });

  it.each([
    ['before the cells', '<xm:sqref>', '<!--kept--><xm:sqref>'],
    [
      'inside the rule',
      '<x14:iconSet iconSet="3Stars">',
      '<!--kept--><x14:iconSet iconSet="3Stars">',
    ],
    [
      'among the thresholds',
      '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>',
      '<!--kept--><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>',
    ],
  ])('turns down one holding a comment %s', async (_what, from, to) => {
    // Nothing that walks child elements ever sees a comment, so it went
    // out with the format without a word.
    const rule =
      '<x14:cfRule type="iconSet" priority="2" id="{1}"><x14:iconSet iconSet="3Stars">' +
      '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
      '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
      '</x14:iconSet></x14:cfRule>';
    const wb = await withExtended(
      1,
      () => rule,
      (xml) => xml.replace(from, to),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(() => ws.removeConditionalFormat('A1:XFD1048576')).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(() => ws.deleteRows(1, 9)).toThrow(
      /holds elements xcelljs does not model/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('takes a wrapper stamped with a revision id away whole', async () => {
    // `bare()` kept the wrapper for that id while the refusal let it
    // pass, so an **empty** `<x14:conditionalFormattings>` was written
    // — the shape Excel changes on open. One rule now answers both.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{1}">',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).not.toContain('extLst');
  });

  it('turns down a wrapper holding an attribute that keeps it standing', async () => {
    // `bare()` would keep the `<ext>` for this one, so taking the last
    // format would leave it empty: refused instead.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        'uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"',
        'uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" foo="1"',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /would take with it what the sheet keeps beside it/u,
    );
  });

  it('takes a wrapper carrying only XML\u2019s own attribute away whole', async () => {
    // `xml:space` is XML itself, not another vocabulary: it says nothing
    // the sheet holds, so it goes with the wrapper it is on.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings xml:space="preserve">',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).not.toContain('extLst');
  });

  it('keeps taking one stamped with Excel\u2019s own revision id', async () => {
    // `xr:uid` names that element and nothing else, so it goes out with
    // it and the sheet loses nothing. `xml:space` is XML\u2019s own.
    const wb = await withExtended(
      1,
      () =>
        '<x14:cfRule xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" ' +
        'xr:uid="{00000000-000E-0000-FFFF-FFFF00000000}" xml:space="preserve" ' +
        'type="iconSet" priority="2" id="{1}"/>',
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    expect(ws.extendedConditionalFormats).toEqual([]);
  });

  it('turns down a wrapper carrying one too', async () => {
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
          'xmlns:z="http://example.com/keep" mc:Ignorable="z" z:keep="42">',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /would take with it what the sheet keeps beside it/u,
    );
  });

  it('turns down taking the last one off by its cells as well', async () => {
    // The wrapper empties on this path too, and nothing checked it:
    // clearing a whole sheet goes this way (`@xcelljs/compat`'s
    // `removeConditionalFormatting()` with no number).
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings><!--kept-->',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormat('A1:XFD1048576')).toThrow(
      /would take with it what the sheet keeps beside it/u,
    );
    // Nothing of the sheet moved with the refusal.
    expect(ws.extendedConditionalFormats).toHaveLength(1);
    expect(ws.conditionalFormats).toHaveLength(1);
    expect(ws.removeConditionalFormat('Z1:Z9')).toBe(false);
  });

  it('turns down a row delete that would take the last one', async () => {
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '<x14:conditionalFormattings>',
        '<x14:conditionalFormattings><!--kept-->',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.deleteRows(1, 9)).toThrow(
      /would go, taking with it what the sheet keeps beside it/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
  });

  it('takes one off by its cells where another `<ext>` keeps the wrapper', async () => {
    // The comment sits under `<extLst>`, which the sparkline `<ext>`
    // keeps standing: nothing of it goes, so nothing is refused.
    const wb = await withExtended(1, undefined, (xml) =>
      xml
        .replace('<extLst>', '<extLst><!--kept-->')
        .replace(
          '</extLst>',
          '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ' +
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:sparklineGroups/></ext></extLst>',
        ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('<!--kept-->');
    expect(written).toContain('sparklineGroups');
  });

  it('takes a 2007 one off a sheet whose `<extLst>` holds no format', async () => {
    // Nothing of 2010 is near going, so what `<extLst>` holds beside
    // the formats is not the removal's business.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'A1>1',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          '<extLst><!--kept--><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ' +
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:sparklineGroups/></ext></extLst></worksheet>',
        ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheet('S')!;
    expect(sheet.removeConditionalFormats([0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await read.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('<!--kept-->');
    expect(written).not.toContain('<conditionalFormatting ');
  });

  describe('taking one rule out of an element', () => {
    // Two rules of its own in one element: the first is cut, the second
    // stays where it was written, and the element keeps its cells.
    const pair = (first: string, second = '') =>
      `<x14:cfRule type="iconSet" priority="2" id="{1}">${first}` +
      '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
      `<x14:cfRule type="iconSet" priority="3" id="{2}">${second}` +
      '<x14:iconSet iconSet="3Triangles"/></x14:cfRule>';

    const written = async (wb: Workbook) =>
      utf8Decode(
        await (
          await OpcPackage.open(await wb.write())
        ).read('/xl/worksheets/sheet1.xml'),
      );

    it('cuts it out and leaves the element standing', async () => {
      const wb = await withExtended(1, () => pair(''));
      const ws = wb.sheet('S')!;
      expect(
        ws.removeConditionalFormats([], [], [{ format: 0, rule: 0 }]),
      ).toBe(true);
      const one = ws.extendedConditionalFormats;
      expect(one).toHaveLength(1);
      expect(one[0]!.rules.map((rule) => rule.iconSet?.name)).toEqual([
        '3Triangles',
      ]);
      const text = await written(wb);
      expect(text).not.toContain('3Stars');
      expect(text).toContain('3Triangles');
      // Its cells and the number the rule left keeps are untouched.
      expect(text).toContain('<xm:sqref>C1:C9</xm:sqref>');
      expect(text).toContain('priority="3"');
    });

    it('takes the element whole once every rule is named', async () => {
      const wb = await withExtended(1, () => pair(''));
      const ws = wb.sheet('S')!;
      expect(
        ws.removeConditionalFormats(
          [],
          [],
          [
            { format: 0, rule: 0 },
            { format: 0, rule: 1 },
          ],
        ),
      ).toBe(true);
      expect(ws.extendedConditionalFormats).toEqual([]);
      expect(await written(wb)).not.toContain('extLst');
    });

    it.each([
      ['markup of its own', '<x14:future/>'],
      [
        'an attribute of another vocabulary',
        '<x14:iconSet xmlns:z="http://example.com/k" z:keep="1" iconSet="3Suns"/>',
      ],
      ['a comment', '<!--kept-->'],
    ])('turns the cut down where the rule holds %s', async (_what, held) => {
      const wb = await withExtended(1, () => pair(held));
      const ws = wb.sheet('S')!;
      expect(() =>
        ws.removeConditionalFormats([], [], [{ format: 0, rule: 0 }]),
      ).toThrow(/holds elements xcelljs does not model/u);
      expect(ws.extendedConditionalFormats).toHaveLength(1);
    });

    it.each([
      ['markup of its own', '<x14:future/>', 'x14:future'],
      [
        'an attribute of another vocabulary',
        '<x14:iconSet xmlns:z="http://example.com/k" z:keep="1" iconSet="3Suns"/>',
        'z:keep',
      ],
      ['a comment', '<!--kept-->', '<!--kept-->'],
    ])(
      'cuts it where the rule that stays holds %s',
      async (_what, held, mark) => {
        // What the other rule holds is not going anywhere, so it is not
        // the cut's business — only what sits inside the rule being cut.
        const wb = await withExtended(1, () => pair('', held));
        const ws = wb.sheet('S')!;
        expect(
          ws.removeConditionalFormats([], [], [{ format: 0, rule: 0 }]),
        ).toBe(true);
        const text = await written(wb);
        expect(text).not.toContain('3Stars');
        expect(text).toContain(mark);
      },
    );

    it('cuts it where the element itself holds a comment, and keeps it', async () => {
      // The cut takes the rule's own bytes and no more, so a comment
      // between the rules stays where it was: nothing is refused.
      const wb = await withExtended(
        1,
        () => pair(''),
        (xml) =>
          xml.replace(
            '<x14:cfRule type="iconSet" priority="3"',
            '<!--kept--><x14:cfRule type="iconSet" priority="3"',
          ),
      );
      const ws = wb.sheet('S')!;
      expect(
        ws.removeConditionalFormats([], [], [{ format: 0, rule: 0 }]),
      ).toBe(true);
      const text = await written(wb);
      expect(text).not.toContain('3Stars');
      expect(text).toContain('<!--kept-->');
      // Taking the whole element is still refused, as it always was.
      expect(() => ws.removeConditionalFormats([], [0])).toThrow(
        /holds elements xcelljs does not model/u,
      );
    });

    it('cuts several out of one element at once', async () => {
      const three =
        '<x14:cfRule type="iconSet" priority="2" id="{1}"><x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
        '<x14:cfRule type="iconSet" priority="3" id="{2}"><x14:iconSet iconSet="3Triangles"/></x14:cfRule>' +
        '<x14:cfRule type="iconSet" priority="4" id="{3}"><x14:iconSet iconSet="5Boxes"/></x14:cfRule>';
      const wb = await withExtended(1, () => three);
      const ws = wb.sheet('S')!;
      expect(
        ws.removeConditionalFormats(
          [],
          [],
          [
            { format: 0, rule: 2 },
            { format: 0, rule: 0 },
          ],
        ),
      ).toBe(true);
      const text = await written(wb);
      expect(text).not.toContain('3Stars');
      expect(text).not.toContain('5Boxes');
      expect(text).toContain('3Triangles');
    });

    it('turns down naming every rule of one holding markup of its own', async () => {
      // Named rule by rule, it still goes whole, so what the element
      // says around them is weighed exactly as it always was.
      const wb = await withExtended(
        1,
        () => pair(''),
        (xml) => xml.replace('<xm:sqref>', '<!--kept--><xm:sqref>'),
      );
      const ws = wb.sheet('S')!;
      expect(() =>
        ws.removeConditionalFormats(
          [],
          [],
          [
            { format: 0, rule: 0 },
            { format: 0, rule: 1 },
          ],
        ),
      ).toThrow(/holds elements xcelljs does not model/u);
      expect(ws.extendedConditionalFormats).toHaveLength(1);
    });

    it('lets the whole removal win where both name the same element', async () => {
      const wb = await withExtended(1, () => pair(''));
      const ws = wb.sheet('S')!;
      expect(
        ws.removeConditionalFormats([], [0], [{ format: 0, rule: 0 }]),
      ).toBe(true);
      expect(ws.extendedConditionalFormats).toEqual([]);
      expect(await written(wb)).not.toContain('extLst');
    });

    it('names the format and the rule it cannot find', async () => {
      const wb = await withExtended(1, () => pair(''));
      const ws = wb.sheet('S')!;
      expect(() =>
        ws.removeConditionalFormats([], [], [{ format: 1, rule: 0 }]),
      ).toThrow(/has no Excel 2010 conditional format \(x14\) 1: it has 1/u);
      expect(() =>
        ws.removeConditionalFormats([], [], [{ format: 0, rule: 2 }]),
      ).toThrow(/0 of this sheet has no rule 2: it has 2/u);
    });
  });

  it('leaves another `<ext>` of the sheet where it is', async () => {
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace(
        '</extLst>',
        '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ' +
          'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
          '<x14:sparklineGroups/></ext></extLst>',
      ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    // The 2010 conditional format goes; what else the sheet keeps in
    // its `<extLst>` stays, and so does the `<extLst>` holding it.
    expect(written).not.toContain('x14:conditionalFormatting');
    expect(written).toContain('sparklineGroups');
    expect(written).toContain('<extLst');
  });

  it('counts a place as the sheet shows it, not as the file writes it', async () => {
    // The first format in the `<extLst>` is the 2010 half of the
    // sheet's own rule, so the sheet does not show it: what the sheet
    // calls 0 is the file's 1, and naming the file's place would take
    // the wrong one.
    const wb = await withExtended(
      2,
      (at) =>
        at === 0
          ? '<x14:cfRule type="dataBar" priority="2" id="{1}"/>'
          : '<x14:cfRule type="iconSet" priority="3" id="{2}"/>',
      (xml) =>
        xml.replace(
          '</cfRule>',
          '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' +
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:id>{1}</x14:id></ext></extLst></cfRule>',
        ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.extendedConditionalFormats.map((one) => one.ranges)).toEqual([
      'D1:D9',
    ]);
    expect(ws.removeConditionalFormats([], [0])).toBe(true);
    expect(ws.extendedConditionalFormats).toEqual([]);
    // The twin of the sheet's own rule is left where it was.
    const written = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(written).toContain('C1:C9');
    expect(written).not.toContain('D1:D9');
  });

  it('turns one down while a rule of the sheet still names it', async () => {
    // The sheet's own rule carries `<x14:id>`, so taking the 2010 half
    // alone would leave that rule naming nothing.
    // One `<x14:conditionalFormatting>` holding two rules: the sheet's
    // own 2007 rule names the first, and the second is of its own, so
    // the sheet shows the format but half of it cannot go.
    const wb = await withExtended(
      1,
      (at) =>
        `<x14:cfRule type="dataBar" priority="2" id="{${at + 1}}"/>` +
        `<x14:cfRule type="iconSet" priority="3" id="{own}"/>`,
      (xml) =>
        xml.replace(
          '</cfRule>',
          '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' +
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:id>{1}</x14:id></ext></extLst></cfRule>',
        ),
    );
    const ws = wb.sheet('S')!;
    expect(ws.extendedConditionalFormats).toHaveLength(1);
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /is named by rules that stay/u,
    );
    expect(ws.extendedConditionalFormats).toHaveLength(1);
    // But taking the 2007 rule with it leaves nothing behind to point
    // at nothing, so both halves may go together.
    expect(ws.removeConditionalFormats([0], [0])).toBe(true);
    expect(ws.extendedConditionalFormats).toEqual([]);
    expect(ws.conditionalFormats).toEqual([]);
  });

  it('turns one down when it holds markup xcelljs does not model', async () => {
    // A comment inside the cells it names: writing them again from the
    // text would lose it.
    const wb = await withExtended(1, undefined, (xml) =>
      xml.replace('C1:C9', 'C1:C9<!--kept-->'),
    );
    const ws = wb.sheet('S')!;
    expect(() => ws.removeConditionalFormats([], [0])).toThrow(
      /holds elements xcelljs does not model/u,
    );
  });

  it('says one written beside a rule of the sheet’s own', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A5', {
      type: 'dataBar',
      color: { rgb: 'FF638EC6' },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    // One `<x14:conditionalFormatting>` holds the Excel 2010 half of
    // several rules: ExcelJS writes a data bar, which its 2007 twin
    // names, beside an icon set of its own icons, which nothing names
    // (measured 4.4.0, 2026-11-27).
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml
          .replace(
            '<dataBar>',
            `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
              '<x14:id>{A}</x14:id></ext></extLst><dataBar>',
          )
          .replace(
            '</worksheet>',
            `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
              '<x14:conditionalFormattings>' +
              `<x14:conditionalFormatting xmlns:xm="${XM}">` +
              '<x14:cfRule type="dataBar" id="{A}"/>' +
              '<x14:cfRule type="iconSet" priority="2" id="{B}"/>' +
              '<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>' +
              '</x14:conditionalFormattings></ext></extLst></worksheet>',
          ),
      ),
    );
    const read = (await Workbook.read(await pkg.write())).sheet('S')!;
    // The element's cells, with only the rule nothing of 2007 names:
    // the data bar is read from its twin, which says the same cells.
    expect(read.extendedConditionalFormats).toEqual([
      {
        ranges: 'A1:A5',
        rules: [{ type: 'iconSet', id: '{B}', priority: 2, cfvo: [] }],
      },
    ]);
    expect(read.conditionalFormats.map((rule) => rule.type)).toEqual([
      'dataBar',
    ]);
    // And the 2010 half of that data bar is there to be read by id.
    expect(read.extendedConditionalFormatTwins.get('{A}')).toEqual({
      type: 'dataBar',
      id: '{A}',
      priority: undefined,
      cfvo: [],
    });
  });

  it('reads what an Excel 2010 rule says, flags and own icons included', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    // A sheet with no `<extLst>` has no twins to speak of.
    expect(ws.extendedConditionalFormatTwins.size).toBe(0);
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'A1>1',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
            '<x14:conditionalFormattings>' +
            `<x14:conditionalFormatting xmlns:xm="${XM}">` +
            '<x14:cfRule type="iconSet" priority="2" id="{1}">' +
            '<x14:iconSet iconSet="3Stars" reverse="1" showValue="0">' +
            '<x14:cfvo type="percent" gte="0"><xm:f>$B$1</xm:f></x14:cfvo>' +
            '<x14:cfIcon iconSet="3Symbols" iconId="2"/>' +
            '<x14:cfIcon/>' +
            '</x14:iconSet></x14:cfRule>' +
            '<x14:cfRule type="dataBar" id="{2}">' +
            '<x14:dataBar border="true" gradient="0" axisPosition="middle" showValue="0">' +
            '<x14:cfvo type="min"/>' +
            // A `<x14:cfvo>` holding something else says no value.
            '<x14:cfvo type="max"><x14:color rgb="FF000000"/></x14:cfvo>' +
            '<x14:negativeFillColor rgb="FFFF0000"/>' +
            '<x14:axisColor theme="1" tint="0.5" indexed="7" auto="1"/>' +
            '</x14:dataBar></x14:cfRule>' +
            // A rule with no `id` is named by nothing, so nothing is
            // its twin and nothing looks it up.
            '<x14:cfRule type="cellIs"/>' +
            '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>' +
            '</x14:conditionalFormattings></ext></extLst></worksheet>',
        ),
      ),
    );
    const read = (await Workbook.read(await pkg.write())).sheet('S')!;
    const [format] = read.extendedConditionalFormats;
    expect(format!.ranges).toBe('C1:C9');
    expect(format!.rules[0]).toEqual({
      type: 'iconSet',
      id: '{1}',
      priority: 2,
      cfvo: [{ type: 'percent', value: '$B$1', gte: false }],
      iconSet: {
        name: '3Stars',
        reverse: true,
        showValue: false,
        custom: false,
        // A `<x14:cfIcon>` saying nothing names no set and icon 0.
        icons: [
          { iconSet: '3Symbols', iconId: 2 },
          { iconSet: '', iconId: 0 },
        ],
      },
    });
    expect(format!.rules[1]).toEqual({
      type: 'dataBar',
      id: '{2}',
      priority: undefined,
      cfvo: [
        { type: 'min', value: undefined, gte: undefined },
        { type: 'max', value: undefined, gte: undefined },
      ],
      dataBar: {
        minLength: 10,
        maxLength: 90,
        showValue: false,
        border: true,
        gradient: false,
        // The schema's default, which is not the one ExcelJS falls back
        // on (MS-XLSX `CT_DataBar`).
        negativeBarColorSameAsPositive: false,
        negativeBarBorderColorSameAsPositive: true,
        axisPosition: 'middle',
        direction: 'context',
        colors: {
          negativeFillColor: { rgb: 'FFFF0000' },
          axisColor: { theme: 1, tint: 0.5, indexed: 7, auto: true },
        },
      },
    });
    expect(format!.rules[2]).toEqual({
      type: 'cellIs',
      id: undefined,
      priority: undefined,
      cfvo: [],
    });
    // Named by their ids, whether or not a 2007 rule names them; the
    // one with no id is in no list of twins.
    expect([...read.extendedConditionalFormatTwins.keys()]).toEqual([
      '{1}',
      '{2}',
    ]);
  });

  it('writes a rule that paints nothing, with no format of its own', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', [
      { type: 'cellIs', operator: 'equal', formula1: 1, stopIfTrue: true },
      { type: 'duplicateValues', style: { font: { bold: true } } },
    ]);
    // Excel writes a `<cfRule>` with no `dxfId` for a rule that paints
    // nothing, and the condition still counts: `stopIfTrue` on it stops
    // the rules below (ExcelJS writes one too, 4.4.0, 2026-12-03).
    const sheet = await sheetXml(await wb.write());
    expect(sheet).toContain(
      '<cfRule type="cellIs" priority="1" stopIfTrue="1" operator="equal">',
    );
    expect(sheet).toContain('<cfRule type="duplicateValues" dxfId="0"');
    const read = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(read.conditionalFormats.map((rule) => rule.style)).toEqual([
      undefined,
      { font: { bold: true } },
    ]);
  });

  it('writes an icon set Excel 2007 cannot spell into the extLst', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let row = 1; row <= 3; row++) ws.cell(row, 1).value = row;
    ws.addConditionalFormat('A1:A3', {
      type: 'iconSet',
      iconSet: '3Stars',
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'percent', value: 33 },
        { type: 'percent', value: 67 },
      ],
    });
    // A second one is named anew: the first's id is the sheet's now,
    // though the `<extLst>` it will be written to does not exist yet.
    ws.addConditionalFormat('B1:B3', {
      type: 'iconSet',
      iconSet: '3Triangles',
    });
    const sheet = await sheetXml(await wb.write());
    expect(sheet).toContain('<x14:iconSet iconSet="3Triangles">');
    expect(sheet).toContain('id="{00000000-0000-0000-0000-000000000002}"');
    // No 2007 rule at all: Excel and ExcelJS write one of these in the
    // `<extLst>` alone (4.4.0 measured, 2026-12-03).
    expect(sheet).not.toContain('<conditionalFormatting');
    // Every element written here declares the prefixes it uses, so it
    // says the same wherever it lands.
    expect(sheet).toContain(
      '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">' +
        `<x14:conditionalFormattings xmlns:x14="${X14}">` +
        `<x14:conditionalFormatting xmlns:x14="${X14}" xmlns:xm="${XM}">` +
        '<x14:cfRule type="iconSet" priority="1" id="{00000000-0000-0000-0000-000000000001}">' +
        '<x14:iconSet iconSet="3Stars">' +
        '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
        '</x14:iconSet></x14:cfRule>' +
        '<xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting>',
    );
    expect(sheet).toContain('</x14:conditionalFormattings></ext></extLst>');
    // And it reads back as the rule it is.
    const read = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(read.extendedConditionalFormats[0]!.rules[0]).toMatchObject({
      type: 'iconSet',
      priority: 1,
      iconSet: { name: '3Stars', reverse: false, showValue: true, icons: [] },
    });
  });

  it('writes a set that picks its own icons, beside the rules there', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'TRUE()',
      style: { font: { bold: true } },
    });
    ws.addConditionalFormat('A1:A3', {
      type: 'iconSet',
      iconSet: '3Arrows',
      reverse: true,
      showValue: false,
      icons: [
        { iconSet: '3Symbols', iconId: 0 },
        { iconSet: '3Flags', iconId: 1 },
        { iconSet: '3Stars', iconId: 2 },
      ],
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'percent', value: 33 },
        { type: 'percent', value: 67 },
      ],
    });
    const sheet = await sheetXml(await wb.write());
    // The 2007 rule of its own stays where it is, and the 2010 one goes
    // to the `<extLst>` with the next number.
    expect(sheet).toContain(
      '<cfRule type="expression" dxfId="0" priority="1">',
    );
    expect(sheet).toContain(
      '<x14:cfRule type="iconSet" priority="2" id="{00000000-0000-0000-0000-000000000001}">' +
        '<x14:iconSet iconSet="3Arrows" reverse="1" showValue="0" custom="1">' +
        '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
        '<x14:cfIcon iconSet="3Symbols" iconId="0"/>' +
        '<x14:cfIcon iconSet="3Flags" iconId="1"/>' +
        '<x14:cfIcon iconSet="3Stars" iconId="2"/>' +
        '</x14:iconSet></x14:cfRule>',
    );
  });

  it('draws no icon where it is told to draw none', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'iconSet',
      iconSet: '3Arrows',
      icons: [
        { iconSet: 'NoIcons', iconId: 0 },
        { iconSet: '3Flags', iconId: 1 },
        { iconSet: '3Flags', iconId: 2 },
      ],
    });
    // MS-XLSX's `CT_CfIcon` takes `NoIcons` for a band that shows none.
    expect(await sheetXml(await wb.write())).toContain(
      '<x14:cfIcon iconSet="NoIcons" iconId="0"/>',
    );
  });

  it('says what an icon set of its own icons may not say', () => {
    const ws = new Workbook().addSheet('S');
    const rule = (icons: unknown) => () =>
      ws.addConditionalFormat('A1:A3', {
        type: 'iconSet',
        iconSet: '3Arrows',
        icons,
      } as never);
    expect(rule([{ iconSet: '3Flags', iconId: 0 }])).toThrow(
      /an icon set of 3 icons needs 3 icons/,
    );
    const three = (one: unknown) => [
      one,
      { iconSet: '3Flags', iconId: 1 },
      { iconSet: '3Flags', iconId: 2 },
    ];
    expect(rule(three(null))).toThrow(/icons\[0\] must be an object/);
    expect(rule(three({ iconSet: '9Moons', iconId: 0 }))).toThrow(
      /icons\[0\].iconSet must be one of/,
    );
    expect(rule(three({ iconSet: '3Flags', iconId: 3 }))).toThrow(
      /icons\[0\].iconId must be a whole number from 0 to 2, not 3/,
    );
    // A hole is no threshold either, and an icon set says where each
    // icon starts: "If this CT_Cfvo element is a child of a
    // CT_IconSet record, this value MUST NOT be max or min"
    // (MS-XLSX, CT_Cfvo), and its formula is held to the absolute
    // production rules.
    const set = (thresholds: unknown) => () =>
      ws.addConditionalFormat('A1:A3', {
        type: 'iconSet',
        iconSet: '3Arrows',
        thresholds,
      } as never);
    expect(
      set([
        { type: 'min' },
        { type: 'percent', value: 50 },
        {
          type: 'max',
        },
      ]),
    ).toThrow(/takes no min threshold/);
    expect(
      set([
        { type: 'formula', value: 'B1' },
        { type: 'percent', value: 50 },
        { type: 'percent', value: 75 },
      ]),
    ).toThrow(/a reference that moves \(B1\): write it as \$B\$1/);
    const gaps: unknown[] = [{ type: 'percent', value: 0 }];
    gaps[2] = { type: 'percent', value: 67 };
    expect(set(gaps)).toThrow(/a threshold's type must be one of/);
    // A hole is no icon: a list three long saying only two things.
    const holed = [{ iconSet: '3Flags', iconId: 0 }];
    holed[2] = { iconSet: '3Flags', iconId: 2 };
    expect(rule(holed)).toThrow(/icons\[1\] must be an object/);
    // `NoIcons` draws nothing, and has only the one place.
    expect(rule(three({ iconSet: 'NoIcons', iconId: 1 }))).toThrow(
      /icons\[0\].iconId must be a whole number from 0 to 0, not 1/,
    );
    expect(ws.conditionalFormats.length).toBe(0);
  });

  it('adds to the Excel 2010 rules a sheet already keeps', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          `<extLst><ext uri="{A}" xmlns:x14="${X14}">` +
            '<x14:conditionalFormattings>' +
            `<x14:conditionalFormatting xmlns:xm="${XM}">` +
            '<x14:cfRule type="iconSet" priority="4" id="{00000000-0000-0000-0000-000000000001}"/>' +
            // One named by nothing: no id of the sheet's to keep clear of.
            '<x14:cfRule type="dataBar" priority="3"/>' +
            '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>' +
            '</x14:conditionalFormattings></ext></extLst></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file
      .sheet('S')!
      .addConditionalFormat('A1:A3', { type: 'iconSet', iconSet: '3Stars' });
    const sheet = await sheetXml(await file.write());
    // Into the group that is there, after the rule it holds, and named
    // anew: the id the sheet already uses is not handed out twice.
    expect(sheet).toContain(
      '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>' +
        `<x14:conditionalFormatting xmlns:x14="${X14}" xmlns:xm="${XM}">` +
        // The sheet's own rule is numbered 4, so the next is 5.
        '<x14:cfRule type="iconSet" priority="5" id="{00000000-0000-0000-0000-000000000002}">',
    );
    expect(sheet.match(/<x14:conditionalFormattings>/g)?.length).toBe(1);
  });

  it('writes into a group another prefix spells, and says its own', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          `<extLst><ext uri="{A}" xmlns:cf="${X14}">` +
            '<cf:conditionalFormattings/></ext></extLst></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file
      .sheet('S')!
      .addConditionalFormat('A1:A3', { type: 'iconSet', iconSet: '3Stars' });
    const sheet = await sheetXml(await file.write());
    // The group is spelled `cf:` there, and nothing binds `x14` around
    // it: what is written says its own prefixes.
    expect(sheet).toContain(`<x14:conditionalFormatting xmlns:x14="${X14}"`);
    // And it is still readable, which it would not be if the prefix
    // were left unbound.
    const read = (await Workbook.read(await file.write())).sheet('S')!;
    expect(read.extendedConditionalFormats[0]!.ranges).toBe('A1:A3');
  });

  it('opens an extLst written as a single tag', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      // With something of its own to say, which opening it must keep.
      utf8Encode(
        xml.replace(
          '</worksheet>',
          '<extLst xmlns:k="urn:k" mc:Ignorable="k" k:marker="1"/></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file
      .sheet('S')!
      .addConditionalFormat('A1:A3', { type: 'iconSet', iconSet: '3Stars' });
    const sheet = await sheetXml(await file.write());
    // Nothing can go inside `<extLst/>` as it stands, so it is opened.
    expect(sheet).toContain(
      '<extLst xmlns:k="urn:k" mc:Ignorable="k" k:marker="1">' +
        '<ext uri="{78C0D931',
    );
    // And the rule is there to read again.
    const read = (await Workbook.read(await file.write())).sheet('S')!;
    expect(read.extendedConditionalFormats[0]!.ranges).toBe('A1:A3');
  });

  it('makes a group of its own in an extLst that holds other things', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        xml.replace(
          '</worksheet>',
          '<extLst><ext uri="{B}"><other/></ext></extLst></worksheet>',
        ),
      ),
    );
    const file = await Workbook.read(await pkg.write());
    file.sheet('S')!.addConditionalFormat('A1:A3', {
      type: 'iconSet',
      iconSet: '5Boxes',
      // `gte: false` says which way a value on the threshold goes.
      thresholds: [
        { type: 'num', value: 0 },
        { type: 'percent', value: 25, gte: false },
        { type: 'percent', value: 50 },
        { type: 'percent', value: 75 },
        { type: 'percent', value: 90 },
      ],
    });
    const sheet = await sheetXml(await file.write());
    expect(sheet).toContain(
      '<ext uri="{B}"><other/></ext>' +
        '<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"',
    );
    expect(sheet).toContain(
      '<x14:iconSet iconSet="5Boxes">' +
        '<x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent" gte="0"><xm:f>25</xm:f></x14:cfvo>',
    );
  });

  it('paints a typeface, a size, an alignment and a protection', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'x';
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'TRUE()',
      style: {
        font: { name: 'Comic Sans MS', size: 20, bold: true },
        alignment: { horizontal: 'center', wrapText: true },
        protection: { locked: false },
      },
    });
    // Excel's dialog offers none of these, but the file takes them all
    // and Excel keeps them: its own object model reported the name and
    // the size back (16.115.2, 2026-12-03).
    const styles = utf8Decode(
      await (await OpcPackage.open(await wb.write())).read('/xl/styles.xml'),
    );
    expect(styles).toContain(
      '<dxf><font><b/><sz val="20"/><name val="Comic Sans MS"/></font>' +
        '<alignment horizontal="center" wrapText="1"/>' +
        '<protection locked="0"/></dxf>',
    );
    const read = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(read.conditionalFormats[0]!.style).toEqual({
      font: { bold: true, size: 20, name: 'Comic Sans MS' },
      alignment: { horizontal: 'center', wrapText: true },
      protection: { locked: false },
    });
  });

  it('spells a gradient stop’s color as a cell’s is spelled', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'TRUE()',
      style: {
        fill: {
          type: 'gradient',
          stops: [
            { position: 0, color: { rgb: '#ff0000' } },
            { position: 1, color: { rgb: '0000FF' } },
          ],
        },
      },
    });
    expect(ws.conditionalFormats[0]!.style).toEqual({
      fill: {
        type: 'gradient',
        stops: [
          { position: 0, color: { rgb: 'FFFF0000' } },
          { position: 1, color: { rgb: 'FF0000FF' } },
        ],
      },
    });
    // A color Excel could not read is turned down before anything is
    // written, as a pattern fill's is.
    expect(() =>
      ws.addConditionalFormat('A1:A3', {
        type: 'expression',
        formula: 'TRUE()',
        style: {
          fill: {
            type: 'gradient',
            stops: [{ position: 0, color: { rgb: 'NOPE' } }],
          },
        },
      }),
    ).toThrow(/use RRGGBB or AARRGGBB/);
    expect(ws.conditionalFormats.length).toBe(1);
  });

  it('paints a gradient, which the file takes though the dialog has none', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addConditionalFormat('A1:A3', {
      type: 'expression',
      formula: 'TRUE()',
      style: {
        fill: {
          type: 'gradient',
          gradient: 'linear',
          degree: 45,
          stops: [
            { position: 0, color: { rgb: 'FFFF0000' } },
            { position: 1, color: { rgb: 'FF0000FF' } },
          ],
        },
      },
    });
    const styles = utf8Decode(
      await (await OpcPackage.open(await wb.write())).read('/xl/styles.xml'),
    );
    expect(styles).toContain(
      '<dxf><fill><gradientFill type="linear" degree="45">' +
        '<stop position="0"><color rgb="FFFF0000"/></stop>' +
        '<stop position="1"><color rgb="FF0000FF"/></stop>' +
        '</gradientFill></fill></dxf>',
    );
    const read = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(read.conditionalFormats[0]!.style).toEqual({
      fill: {
        type: 'gradient',
        gradient: 'linear',
        degree: 45,
        stops: [
          { position: 0, color: { rgb: 'FFFF0000' } },
          { position: 1, color: { rgb: 'FF0000FF' } },
        ],
      },
    });
  });
});
