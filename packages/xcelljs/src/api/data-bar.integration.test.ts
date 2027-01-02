import type { ConditionalFormat } from './conditional-format';

import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Decode } from '../util/bytes';
import { Workbook } from './workbook';

type Bar = Extract<ConditionalFormat, { type: 'dataBar' }>;

const color = { rgb: 'FF638EC6' };
const bar = (more: object = {}): Bar => ({ type: 'dataBar', color, ...more });

function book(more: object, range = 'A1:A4'): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  [1, 5, -3, 8].forEach((value, at) => {
    ws.cell(at + 1, 1).value = value;
  });
  ws.addConditionalFormat(range, bar(more));
  return wb;
}

async function xmlOf(wb: Workbook): Promise<string> {
  const pkg = await OpcPackage.open(await wb.write());
  expect(await pkg.check()).toEqual([]);
  return utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
}

/** What the one bar's Excel 2010 half says. */
const extended = (xml: string) =>
  /<x14:dataBar.*<\/x14:dataBar>/u.exec(xml)?.[0];

const twinOf = (wb: Workbook, sheet = 0, at = 0) => {
  const ws = wb.sheets[sheet]!;
  return ws.extendedConditionalFormatTwins.get(
    ws.conditionalFormats[at]!.x14Id!,
  );
};

describe('a data bar as Excel 2010 draws one', () => {
  it('is written only where something says so', async () => {
    expect(await xmlOf(book({ showValue: false }))).not.toContain('x14');
    const xml = await xmlOf(book({ gradient: false, showValue: false }));
    // The form Excel writes: the rule names its other half by id.
    expect(xml).toContain(
      '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' +
        'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
        '<x14:id>{00000000-0000-0000-0000-000000000001}</x14:id></ext></extLst></cfRule>',
    );
    expect(xml).toContain(
      '<x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}">',
    );
    expect(extended(xml)).toBe(
      '<x14:dataBar minLength="0" maxLength="100" showValue="0" gradient="0">' +
        '<x14:cfvo type="min"/><x14:cfvo type="max"/>' +
        '<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor auto="1"/>' +
        '</x14:dataBar>',
    );
  });

  it('carries every choice of Excel’s dialog', async () => {
    const blue = { rgb: 'FF0000FF' };
    const xml = await xmlOf(
      book({
        thresholds: [
          { type: 'num', value: 0, gte: false },
          { type: 'formula', value: '$Z$1&"<"' },
        ],
        minLength: 10,
        maxLength: 90,
        border: blue,
        negativeColor: 'same',
        negativeBorder: { theme: 4 },
        axisPosition: 'middle',
        axisColor: blue,
        direction: 'rightToLeft',
      }),
    );
    expect(extended(xml)).toBe(
      '<x14:dataBar minLength="10" maxLength="90" border="1" ' +
        'direction="rightToLeft" negativeBarColorSameAsPositive="1" ' +
        'negativeBarBorderColorSameAsPositive="0" axisPosition="middle">' +
        '<x14:cfvo type="num" gte="0"><xm:f>0</xm:f></x14:cfvo>' +
        '<x14:cfvo type="formula"><xm:f>$Z$1&amp;"&lt;"</xm:f></x14:cfvo>' +
        '<x14:borderColor rgb="FF0000FF"/>' +
        '<x14:negativeBorderColor theme="4"/>' +
        '<x14:axisColor rgb="FF0000FF"/></x14:dataBar>',
    );
    // No axis, so no color for one.
    expect(extended(await xmlOf(book({ axisPosition: 'none' })))).toContain(
      'axisPosition="none"><x14:cfvo type="min"/><x14:cfvo type="max"/>' +
        '<x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar>',
    );
  });

  it('takes the ends Excel calls automatic', async () => {
    const wb = book({
      thresholds: [{ type: 'autoMin' }, { type: 'autoMax' }],
    });
    // Excel 2007 has no word for them, and is told the nearest ones.
    expect(wb.sheets[0]!.conditionalFormats[0]!['thresholds']).toEqual([
      { type: 'min' },
      { type: 'max' },
    ]);
    expect(twinOf(wb)!.cfvo.map((end) => end.type)).toEqual([
      'autoMin',
      'autoMax',
    ]);
  });

  it('refuses what a bar cannot be', () => {
    for (const [more, why] of [
      [{ minLength: -1 }, /minLength must be a whole number from 0 to 100/],
      [{ maxLength: 50.5 }, /maxLength must be a whole number from 0 to 100/],
      [{ minLength: 60, maxLength: 50 }, /minLength \(60\) is over/],
      [{ gradient: 1 }, /gradient/],
      [{ axisPosition: 'left' }, /axisPosition must be one of automatic/],
      [{ direction: 'up' }, /direction must be one of context/],
      [{ border: { rgb: 'nope' } }, /invalid color "nope"/],
      [{ negativeColor: 'other' }, /negativeColor/],
      [{ gradient: false, thresholds: [{ type: 'min' }] }, /takes 2/],
      [{ gradient: false, thresholds: [null, null] }, /threshold's type/],
      [{ thresholds: [{ type: 'autoMin' }, { type: 'num' }] }, /needs a value/],
    ] as const)
      expect(() => book(more)).toThrow(why);
  });

  it('counts on past the halves a sheet already has', () => {
    const ws = book({ gradient: false }).sheets[0]!;
    ws.addConditionalFormat('B1:B4', [bar(), bar({ maxLength: 90 })]);
    expect(ws.conditionalFormats.map((one) => one.x14Id?.at(-2))).toEqual([
      '1',
      undefined,
      '2',
    ]);
  });

  it('moves, copies and goes with the cells it is on', async () => {
    const wb = book({ gradient: false });
    const ws = wb.sheets[0]!;
    ws.insertRows(1, 2);
    expect(await xmlOf(wb)).toContain('<xm:sqref>A3:A6</xm:sqref>');
    ws.insertCopiedRows(20, 3, 4);
    expect(ws.conditionalFormats.map((rule) => rule.ranges)).toEqual([
      ['A3:A6'],
      ['A20:A23'],
    ]);
    // Each has a half of its own, in the workbook and in its file.
    for (const book of [wb, await Workbook.read(await wb.write())]) {
      const ids = book.sheets[0]!.conditionalFormats.map((one) => one.x14Id);
      expect(new Set(ids).size).toBe(2);
      for (const at of [0, 1])
        expect(twinOf(book, 0, at)!.dataBar!.gradient).toBe(false);
    }
    // A sheet whose name is a word of the markup is copied like another.
    ws.name = 'Data';
    wb.copySheet('Data');
    const back = await Workbook.read(await wb.write());
    expect(twinOf(back, 1)!.dataBar!.gradient).toBe(false);
    ws.removeConditionalFormat('A1:A30');
    const first = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet1.xml'),
    );
    expect(first).not.toContain('dataBar');
  });

  it('refuses a copy whose bar would go on reading the original', () => {
    for (const value of ['Data!$B$1', "'Data:Other'!$B$1"]) {
      const wb = new Workbook();
      wb.addSheet('Data').addConditionalFormat(
        'A1:A4',
        bar({
          gradient: false,
          thresholds: [{ type: 'min' }, { type: 'formula', value }],
        }),
      );
      wb.addSheet('Other');
      expect(() => wb.copySheet('Data')).toThrow(/cannot copy sheet "Data"/);
    }
  });
});
