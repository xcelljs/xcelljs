/**
 * Conditional formatting through the compat surface, against what
 * ExcelJS 4.4.0 gave for the same code (measured 2026-11-27).
 */
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { repack } from './testing/package';

/** One part out of a written package, by name. */
async function partOf(wb: Workbook, name: string): Promise<string | undefined> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const text = new TextDecoder();
  for (let i = 0; i + 4 <= bytes.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const method = view.getUint16(i + 8, true);
    const compressed = view.getUint32(i + 18, true);
    const nameLength = view.getUint16(i + 26, true);
    const extraLength = view.getUint16(i + 28, true);
    const start = i + 30 + nameLength + extraLength;
    if (text.decode(bytes.subarray(i + 30, i + 30 + nameLength)) !== name)
      continue;
    const data = bytes.subarray(start, start + compressed);
    return text.decode(method === 0 ? data : inflateRawSync(data));
  }
  return undefined;
}

const green = {
  type: 'pattern' as const,
  pattern: 'solid' as const,
  bgColor: { argb: 'FF00FF00' },
};

function sheet(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  for (let r = 1; r <= 7; r++)
    for (let c = 1; c <= 5; c++) ws.getCell(r, c).value = r * c;
  return wb;
}

describe('a rule drawing a gradient', () => {
  it('writes the gradient ExcelJS writes, which Excel reads', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'expression',
          priority: 1,
          formulae: ['A1>1'],
          style: {
            fill: {
              type: 'gradient',
              gradient: 'angle',
              degree: 45,
              stops: [
                { position: 0, color: { argb: 'FFFF0000' } },
                { position: 1, color: { argb: 'FF0000FF' } },
              ],
            },
          },
        },
      ],
    } as never);
    // Excel's conditional formatting dialog offers no gradient, but the
    // file takes one: these are the bytes ExcelJS writes, which Excel
    // 16.115.2 opened without a word (2026-12-03). A file's angle
    // gradient says nothing of its kind, as `linear` is the default.
    expect(await partOf(wb, 'xl/styles.xml')).toContain(
      '<dxfs count="1"><dxf><fill><gradientFill degree="45">' +
        '<stop position="0"><color rgb="FFFF0000"/></stop>' +
        '<stop position="1"><color rgb="FF0000FF"/></stop>' +
        '</gradientFill></fill></dxf></dxfs>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(
      back.getWorksheet('S')!.conditionalFormattings[0]!.rules[0]!['style'],
    ).toEqual({
      fill: {
        type: 'gradient',
        gradient: 'angle',
        degree: 45,
        stops: [
          { position: 0, color: { argb: 'FFFF0000' } },
          { position: 1, color: { argb: 'FF0000FF' } },
        ],
      },
    });
  });
});

describe('the icon set ExcelJS takes by default', () => {
  it('goes by the name Excel has for it', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'iconSet',
          iconSet: '3TrafficLights',
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33 },
            { type: 'percent', value: 67 },
          ],
        },
      ],
    });
    expect(ws.core.conditionalFormats[0]).toMatchObject({
      iconSet: '3TrafficLights1',
    });
  });
});

describe('an icon set Excel 2007 cannot spell', () => {
  it('writes the bytes ExcelJS writes, and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    for (let row = 1; row <= 3; row++) ws.getCell('A' + row).value = row;
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'iconSet',
          custom: true,
          iconSet: '3Arrows',
          showValue: false,
          reverse: true,
          icons: [
            { iconSet: '3Symbols', iconId: 0 },
            { iconSet: '3Flags', iconId: 1 },
            { iconSet: '3Stars', iconId: 2 },
          ],
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33 },
            { type: 'percent', value: 67 },
          ],
        },
      ],
    } as never);
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    // ExcelJS writes no 2007 rule for one of these either, and its
    // `<x14:iconSet>` says the same (4.4.0, 2026-12-03). Only the `id`
    // differs: ExcelJS writes a GUID, compat counts up so that the
    // same workbook writes the same bytes twice.
    expect(sheet).not.toContain('<conditionalFormatting');
    expect(sheet).toContain(
      '<x14:iconSet iconSet="3Arrows" reverse="1" showValue="0" custom="1">' +
        '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>' +
        '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
        '<x14:cfIcon iconSet="3Symbols" iconId="0"/>' +
        '<x14:cfIcon iconSet="3Flags" iconId="1"/>' +
        '<x14:cfIcon iconSet="3Stars" iconId="2"/>' +
        '</x14:iconSet>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.conditionalFormattings[0]!.rules[0]).toEqual(
      {
        type: 'iconSet',
        priority: 1,
        x14Id: '{00000000-0000-0000-0000-000000000001}',
        iconSet: '3Arrows',
        reverse: true,
        showValue: false,
        custom: true,
        icons: [
          { iconSet: '3Symbols', iconId: 0 },
          { iconSet: '3Flags', iconId: 1 },
          { iconSet: '3Stars', iconId: 2 },
        ],
        cfvo: [
          { type: 'percent', value: 0 },
          { type: 'percent', value: 33 },
          { type: 'percent', value: 67 },
        ],
      },
    );
  });
});

describe('a rule read back and added again', () => {
  it('takes the `x14Id` the read put on it, and names the new one anew', async () => {
    const made = new Workbook();
    const ws = made.addWorksheet('S');
    for (let row = 1; row <= 3; row++) ws.getCell('A' + row).value = row;
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const back = new Workbook();
    await back.xlsx.load(await made.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.conditionalFormattings[0]!;
    expect(read.rules[0]!['x14Id']).toBe(
      '{00000000-0000-0000-0000-000000000001}',
    );
    // Handing a rule straight back is how a sheet is copied: the name
    // the file gave it is taken and let go, and the new rule is named
    // where it lands.
    const other = back.addWorksheet('T');
    other.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [...(read.rules as never[])],
    } as never);
    const sheet = await partOf(back, 'xl/worksheets/sheet2.xml');
    expect(sheet).toContain('<x14:iconSet iconSet="3Stars">');
    expect(sheet).toContain('id="{00000000-0000-0000-0000-000000000001}"');
  });
});

describe('editing the Excel 2010 rules a file already holds', () => {
  /** A workbook holding one `x14` icon-set rule, read back from a file. */
  const held = async () => {
    const made = new Workbook();
    const ws = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) ws.getCell('A' + row).value = row;
    for (let row = 1; row <= 5; row++) ws.getCell('C' + row).value = row;
    ws.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    ws.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [{ type: 'iconSet', iconSet: '3Triangles' }],
    } as never);
    const back = new Workbook();
    await back.xlsx.load(await made.xlsx.writeBuffer());
    return back;
  };

  it('takes the one at that place, and leaves the one beside it', async () => {
    // The chunk is nothing but a 2010 rule, so there is no 2007 element
    // to name it by: before this the core had no way to reach it and
    // compat refused. ExcelJS takes it by its place (4.4.0, measured
    // 2026-12-16).
    const wb = await held();
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'A1:A5',
      'C1:C5',
    ]);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['C1:C5']);
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<xm:sqref>C1:C5</xm:sqref>');
    expect(sheet).not.toContain('<xm:sqref>A1:A5</xm:sqref>');
    // The cells it was over are untouched.
    expect(sheet).toContain('<v>1</v>');
  });

  it('leaves no empty `<extLst>` when the last one goes, and keeps what else is in it', async () => {
    const wb = await held();
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(sheet).not.toContain('x14:conditionalFormatting');
    expect(sheet).not.toContain('extLst');
  });

  it('keeps two of its own over the same cells apart', async () => {
    // ExcelJS does **not** merge two Excel 2010 elements over the same
    // cells: with no 2007 element on the sheet its merge returns the
    // 2010 list untouched, so each is a chunk of its own and taking
    // the first leaves the second (4.4.0, measured 2026-12-17).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    for (const set of ['3Stars', '3Triangles'])
      sheet.addConditionalFormatting({
        ref: 'A1:A5',
        rules: [{ type: 'iconSet', iconSet: set }],
      } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(2);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toHaveLength(1);
    const left = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(left).not.toContain('3Stars');
    expect(left).toContain('3Triangles');
  });

  it('takes a chunk that is a 2007 rule and a 2010 one over the same cells', async () => {
    // The shape ExcelJS writes for a data bar beside an icon set of its
    // own icons: one `<x14:conditionalFormatting>` holding the data
    // bar's twin and the icon set, with a 2007 element beside it.
    // ExcelJS takes the chunk by its place (4.4.0, measured 2026-12-16).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 5; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'dataBar',
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: { argb: 'FF638EC6' },
        },
        {
          type: 'iconSet',
          iconSet: '3Stars',
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33 },
            { type: 'percent', value: 67 },
          ],
        },
      ],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 9,
          style: {},
        },
      ],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings[0]!.rules.map((r) => r.type)).toEqual([
      'dataBar',
      'iconSet',
    ]);
    ws.removeConditionalFormatting(0);
    // The chunk beside it stays, so this is no clear-all in disguise.
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['C1:C5']);
    const left = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(left).not.toContain('dataBar');
    expect(left).not.toContain('3Stars');
    expect(left).not.toContain('<xm:sqref>A1:A5</xm:sqref>');
    expect(left).toContain('sqref="C1:C5"');
  });

  it('puts one of its own in the last 2007 chunk over its cells', async () => {
    // ExcelJS's ref map is `cfMap[cf.ref] = cf`, so a later chunk over
    // the same cells overwrites an earlier one and the 2010 rule joins
    // the last (4.4.0, measured 2026-12-17).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    for (const [formula, priority] of [
      ['A1>1', 1],
      ['A1>2', 2],
    ] as const)
      sheet.addConditionalFormatting({
        ref: 'A1:A5',
        rules: [
          { type: 'expression', formulae: [formula], priority, style: {} },
        ],
      } as never);
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.rules.length)).toEqual([
      1, 2,
    ]);
    // Taking the first leaves the second whole, icon and all.
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings.map((one) => one.rules.length)).toEqual([
      2,
    ]);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain('3Stars');
  });

  it('gives each of its own a chunk where no 2007 chunk has its cells', async () => {
    // One `<x14:conditionalFormatting>` holding two own rules becomes
    // **two** chunks when some 2007 chunk exists elsewhere: ExcelJS
    // walks rule by rule and never grows its ref map (4.4.0, 2026-12-17).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 5; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [
        { type: 'expression', formulae: ['C1>1'], priority: 1, style: {} },
      ],
    } as never);
    // One element holding two own rules, as ExcelJS writes it.
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="iconSet" priority="8" id="{S}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<x14:cfRule type="iconSet" priority="9" id="{T}">' +
                  '<x14:iconSet iconSet="3Triangles"/></x14:cfRule>' +
                  '<xm:sqref>A1:A5</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'C1:C5',
      'A1:A5',
      'A1:A5',
    ]);
    // Half of one element goes on its own: the rule is cut out and the
    // element stays, with its cells and the rule left as written — the
    // same two chunks ExcelJS is left with (4.4.0, measured 2026-12-18).
    ws.removeConditionalFormatting(1);
    expect(
      ws.conditionalFormattings.map((one) => [
        one.ref,
        one.rules.map((r) => (r as { iconSet?: string }).iconSet ?? r.type),
      ]),
    ).toEqual([
      ['C1:C5', ['expression']],
      ['A1:A5', ['3Triangles']],
    ]);
    // The element is still one element, cells and all.
    const part = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(part).not.toContain('3Stars');
    expect(part).toContain('<xm:sqref>A1:A5</xm:sqref>');
    // Naming the rest of it takes the element whole.
    ws.removeConditionalFormatting(
      (one: { ref: string }) => one.ref !== 'A1:A5',
    );
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['C1:C5']);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      'x14:conditionalFormatting',
    );
  });

  /**
   * A file shaped as ExcelJS writes a data bar beside an icon set of
   * its own: the 2007 data bar naming its 2010 twin, a 2007 `cellIs`
   * over the same cells, and **one** 2010 element holding the twin and
   * the icon set. The twin goes to the data bar's chunk and the icon
   * set joins the last chunk over those cells, so each chunk holds half
   * of that element.
   */
  const twinFile = async (): Promise<Uint8Array> => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 9,
          style: {},
        },
      ],
    } as never);
    return repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<conditionalFormatting',
                '<conditionalFormatting sqref="A1:A5">' +
                  '<cfRule type="dataBar" priority="1"><dataBar>' +
                  '<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/>' +
                  `</dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
                  '<x14:id>{1}</x14:id></ext></extLst></cfRule>' +
                  '</conditionalFormatting><conditionalFormatting',
              )
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="dataBar" priority="1" id="{1}"/>' +
                  '<x14:cfRule type="iconSet" priority="2" id="{2}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<xm:sqref>A1:A5</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
  };

  it('takes a chunk half of whose 2010 element is a twin', async () => {
    // ExcelJS writes a data bar's 2010 half and an icon set of its own
    // icons into **one** element, and its twin goes to the data bar's
    // chunk while the icon set joins the last chunk over those cells.
    // Each chunk then holds half of that element, so neither can go
    // alone — ExcelJS takes both (4.4.0, measured 2026-12-17).
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 9,
          style: {},
        },
      ],
    } as never);
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              // The data bar's 2007 half, naming its 2010 twin, before
              // the chunk the file already holds.
              .replace(
                '<conditionalFormatting',
                '<conditionalFormatting sqref="A1:A5">' +
                  '<cfRule type="dataBar" priority="1"><dataBar>' +
                  '<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/>' +
                  `</dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
                  '<x14:id>{1}</x14:id></ext></extLst></cfRule>' +
                  '</conditionalFormatting><conditionalFormatting',
              )
              // One 2010 element holding that twin and an icon set of
              // its own, as ExcelJS writes the pair.
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="dataBar" priority="1" id="{1}"/>' +
                  '<x14:cfRule type="iconSet" priority="2" id="{2}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<xm:sqref>A1:A5</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['dataBar'], ['cellIs', 'iconSet']]);
    // Each chunk holds half of that one element, and either half goes
    // on its own: the rules that stay are left where they were written,
    // as ExcelJS leaves them (4.4.0, measured 2026-12-18).
    ws.removeConditionalFormatting(1);
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['dataBar']]);
    const left = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(left).not.toContain('3Stars');
    expect(left).toContain('x14:cfRule');
  });

  it('takes a second chunk after the first has gone', async () => {
    // ExcelJS groups once when the file is read and splices its own
    // array, so a second removal by number just works. compat works the
    // grouping out from the sheet each time, and used to refuse here
    // because the 2007 elements had changed. Taking a chunk away leaves
    // the rest where they were, so the number still names the same
    // thing and both calls go through — ExcelJS ends with nothing, as
    // this does (4.4.0, measured 2026-12-18).
    const wb = new Workbook();
    await wb.xlsx.load(await twinFile());
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['cellIs', 'iconSet']]);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
  });

  it('counts the chunks that are left, not the ones that were', async () => {
    // After the first chunk goes, 1 is one past the end, so it takes
    // nothing — `splice` counts, and ExcelJS gives the same.
    const wb = new Workbook();
    await wb.xlsx.load(await twinFile());
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    ws.removeConditionalFormatting(1);
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['cellIs', 'iconSet']]);
  });

  it('takes a number quietly once everything has been cleared', async () => {
    // Clearing them all leaves no 2010 rule to be grouped, so a number
    // after it names nothing and takes nothing — as ExcelJS's splice
    // past the end does — rather than meeting the refusal.
    const wb = new Workbook();
    await wb.xlsx.load(await twinFile());
    const ws = wb.getWorksheet('S')!;
    // Read first, so the grouping is pinned while the sheet still holds
    // the 2010 rules and the clearing really moves it.
    expect(ws.conditionalFormattings).toHaveLength(2);
    ws.removeConditionalFormatting();
    expect(ws.conditionalFormattings).toEqual([]);
    expect(() => ws.removeConditionalFormatting(0)).not.toThrow();
    expect(ws.conditionalFormattings).toEqual([]);
  });

  /** A 2007 chunk and two 2010 formats, so a number has a place to count from. */
  const threeFile = async (): Promise<Uint8Array> => {
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'B', 'C', 'E'])
      for (let row = 1; row <= 10; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      // On rows the delete leaves alone, so a chunk stays in front of
      // the 2010 ones and 1 has something to count from.
      ref: 'E6:E10',
      rules: [
        { type: 'expression', formulae: ['E6>1'], priority: 1, style: {} },
      ],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'C6:C10',
      rules: [{ type: 'iconSet', iconSet: '3Triangles' }],
    } as never);
    return new Uint8Array(
      (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
  };

  it('turns down a number once a row delete took a 2010 format off', async () => {
    // The rows the 3Stars covered go, so compat's list loses that chunk
    // and 1 names the 3Triangles. ExcelJS moves neither the cells nor
    // its list, so 1 still names the 3Stars there and the 3Triangles
    // stays. Taking it would be taking the wrong one (4.4.0, measured
    // 2026-12-18).
    const wb = new Workbook();
    await wb.xlsx.load(await threeFile());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(3);
    ws.spliceRows(1, 5);
    expect(
      ws.conditionalFormattings.map((one) => one.rules[0]!.iconSet),
    ).toEqual([undefined, '3Triangles']);
    expect(() => ws.removeConditionalFormatting(1)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
    // And nothing of the sheet moved with the refusal.
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain(
      '3Triangles',
    );
  });

  it('turns down a number once a column delete took one off', async () => {
    // The same, laid along columns: taking column A away takes the
    // 3Stars with it.
    const wb = new Workbook();
    await wb.xlsx.load(await threeFile());
    const ws = wb.getWorksheet('S')!;
    ws.spliceColumns(1, 1);
    expect(
      ws.conditionalFormattings.map((one) => one.rules[0]!.iconSet),
    ).toEqual([undefined, '3Triangles']);
    expect(() => ws.removeConditionalFormatting(1)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
  });

  it('starts counting again once everything has been cleared', async () => {
    // Clearing them all puts both libraries back to an empty list, so
    // whatever a splice had parted is behind them: a number answers to
    // the same nothing, and what is added after it counts from there.
    const wb = new Workbook();
    await wb.xlsx.load(await threeFile());
    const ws = wb.getWorksheet('S')!;
    ws.spliceRows(1, 5);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
    ws.removeConditionalFormatting();
    expect(ws.conditionalFormattings).toEqual([]);
    ws.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        { type: 'expression', formulae: ['A1>1'], priority: 1, style: {} },
      ],
    } as never);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
  });

  it('turns down a number after a splice took a formatting away', async () => {
    // The rows the 2007 element covered went with the splice, so compat
    // has one chunk where ExcelJS — which moves neither the cells nor
    // its own list — still has two. 0 means the 2010 format here and
    // the 2007 element there, so it is refused (4.4.0, measured
    // 2026-12-18: ExcelJS ends with the 3Stars still on, compat would
    // have ended with nothing).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 20; row++) {
      sheet.getCell('A' + row).value = row;
      sheet.getCell('C' + row).value = row;
    }
    sheet.addConditionalFormatting({
      ref: 'C10:C15',
      rules: [
        { type: 'expression', formulae: ['C10>1'], priority: 1, style: {} },
      ],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'C10:C15',
      'A1:A5',
    ]);
    ws.spliceRows(10, 6);
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['A1:A5']);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
  });

  it('turns down a number after a splice folded a 2010 rule into a chunk', async () => {
    // The 2010 rule covers one row more than the 2007 element does, so
    // they are a chunk each. Taking that row out brings its cells onto
    // the element's, and compat reads the two as **one** chunk — while
    // ExcelJS, which does not move a formatting's cells at all, still
    // has two. 0 would then take both rules here and one there, so it
    // is refused rather than taken (4.4.0, measured 2026-12-18).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 8; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 1,
          style: {},
        },
      ],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'A1:A6',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    // Without reading the list first too: the grouping is pinned before
    // the cells move either way, not at the first question asked.
    for (const readFirst of [true, false]) {
      const wb = new Workbook();
      await wb.xlsx.load(await made.xlsx.writeBuffer());
      const ws = wb.getWorksheet('S')!;
      if (readFirst)
        expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
          'A1:A5',
          'A1:A6',
        ]);
      ws.spliceRows(6, 1);
      expect(
        ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
      ).toEqual([['cellIs', 'iconSet']]);
      expect(() => ws.removeConditionalFormatting(0)).toThrow(
        /cannot remove the conditional formatting by its place/u,
      );
    }
  });

  it('turns down a number after a column splice folded one in', async () => {
    // The same collision laid along columns, and the same answer: the
    // 2010 rule covers one column more, taking it out brings the two
    // refs together, and compat reads one chunk where ExcelJS has two.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'B', 'C', 'D', 'E', 'F'])
      sheet.getCell(col + '1').value = col;
    sheet.addConditionalFormatting({
      ref: 'A1:E1',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 1,
          style: {},
        },
      ],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'A1:F1',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    ws.spliceColumns(6, 1);
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['cellIs', 'iconSet']]);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
  });

  it('carries the pinning through a filter too', async () => {
    // The filter path asks the same question of the same grouping, so
    // what a number may do after a removal a filter may do as well.
    const wb = new Workbook();
    await wb.xlsx.load(await twinFile());
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    ws.removeConditionalFormatting(
      (one: { rules: { type: string }[] }) => one.rules[0]!.type !== 'cellIs',
    );
    expect(ws.conditionalFormattings).toEqual([]);
  });

  it('still turns down a number once the grouping has really moved', async () => {
    // Here the first removal does move the rest: two 2010 formats that
    // stood apart while a 2007 element named their cells come together
    // into one chunk once it has gone, so the next number would name
    // something else than ExcelJS's would. That one is still refused.
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 5; row++) sheet.getCell(col + row).value = row;
    // Over **other** cells, so neither 2010 element joins its chunk and
    // the two stand apart. Taking it away leaves the sheet with no 2007
    // element at all, and that is the branch where compat's grouping
    // reads them as one chunk while ExcelJS keeps them apart.
    sheet.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [
        { type: 'expression', formulae: ['C1>1'], priority: 1, style: {} },
      ],
    } as never);
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace(
              '</worksheet>',
              `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                // One element holding both rules, as ExcelJS writes
                // the two of one `addConditionalFormatting` call.
                // While the 2007 element stands they are a chunk
                // each; with it gone the element itself is the chunk,
                // and one number would name both.
                `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                '<x14:cfRule type="iconSet" priority="1" id="{A1}">' +
                '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                '<x14:cfRule type="iconSet" priority="2" id="{A2}">' +
                '<x14:iconSet iconSet="3Triangles"/></x14:cfRule>' +
                '<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>' +
                '</x14:conditionalFormattings></ext></extLst></worksheet>',
            ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
  });

  it('goes on after rows are taken out between two removals', async () => {
    // This splice moves what the ranges say but leaves the grouping
    // alone — no chunk gains or loses a rule — so the number still
    // names what it named. One that does regroup is the test below.
    const wb = new Workbook();
    await wb.xlsx.load(await twinFile());
    const ws = wb.getWorksheet('S')!;
    ws.removeConditionalFormatting(0);
    ws.spliceRows(2, 1);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
  });

  it('takes two chunks of one element in a single call', async () => {
    // Both chunks name the same element, so the rules gather together
    // and it goes whole — one call, not two.
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 5; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [
        { type: 'expression', formulae: ['C1>1'], priority: 1, style: {} },
      ],
    } as never);
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="iconSet" priority="2" id="{1}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<x14:cfRule type="iconSet" priority="3" id="{2}">' +
                  '<x14:iconSet iconSet="3Triangles"/></x14:cfRule>' +
                  '<xm:sqref>A1:A5</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(3);
    // The filter says what stays, as ExcelJS's `Array.filter` does.
    ws.removeConditionalFormatting(
      (one: { ref: string }) => one.ref !== 'A1:A5',
    );
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['C1:C5']);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      'x14:conditionalFormatting',
    );
  });

  it('takes the other half of such an element too', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 9,
          style: {},
        },
      ],
    } as never);
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<conditionalFormatting',
                '<conditionalFormatting sqref="A1:A5">' +
                  '<cfRule type="dataBar" priority="1"><dataBar>' +
                  '<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/>' +
                  `</dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
                  '<x14:id>{1}</x14:id></ext></extLst></cfRule>' +
                  '</conditionalFormatting><conditionalFormatting',
              )
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="dataBar" priority="1" id="{1}"/>' +
                  '<x14:cfRule type="iconSet" priority="2" id="{2}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<xm:sqref>A1:A5</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    // Taking the data bar's chunk takes its 2007 rule and the twin that
    // stands beside it, leaving the icon set where it was written.
    ws.removeConditionalFormatting(0);
    expect(
      ws.conditionalFormattings.map((one) => one.rules.map((r) => r.type)),
    ).toEqual([['cellIs', 'iconSet']]);
    const left = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(left).toContain('3Stars');
    expect(left).not.toContain('dataBar');
  });

  it('turns down a place once something has been added over the 2010 rules', async () => {
    // ExcelJS puts a new chunk at the **end** of the array it grouped
    // when it read the file, after the 2010 chunk; compat works the
    // grouping out from the file, where a 2007 element comes first. So
    // 0 names the 2010 chunk in one and the new one in the other
    // (4.4.0, measured 2026-12-18). Refused rather than taken.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(1);
    ws.addConditionalFormatting({
      ref: 'E1:E5',
      rules: [
        { type: 'expression', formulae: ['E1>1'], priority: 5, style: {} },
      ],
    } as never);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
    // Neither of them moved with the refusal.
    expect(ws.conditionalFormattings).toHaveLength(2);
  });

  it('turns down a place once one of its own lands on a 2007 chunk', async () => {
    // Adding a 2010 rule over cells a 2007 element already names reads
    // into that element's chunk here, while ExcelJS leaves the new one
    // standing on its own at the end of the array it grouped: 0 is the
    // 2007 chunk in one and holds both in the other, so a number would
    // take two where ExcelJS takes one (4.4.0, measured 2026-12-18).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (let row = 1; row <= 5; row++) sheet.getCell('A' + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 1,
          style: {},
        },
      ],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
    expect(ws.conditionalFormattings).toHaveLength(1);
  });

  it('takes a place again once the sheet has been written and read', async () => {
    // The way round the refusal that apps/docs/migration.md gives: written
    // out and read again, both libraries group from the file and the
    // numbers agree (4.4.0, measured 2026-12-18).
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'E1:E5',
      rules: [
        { type: 'expression', formulae: ['E1>1'], priority: 5, style: {} },
      ],
    } as never);
    expect(() => ws.removeConditionalFormatting(0)).toThrow();
    const again = new Workbook();
    await again.xlsx.load(await wb.xlsx.writeBuffer());
    const back = again.getWorksheet('S')!;
    expect(back.conditionalFormattings.map((one) => one.ref)).toEqual([
      'E1:E5',
      'A1:A5',
    ]);
    back.removeConditionalFormatting(0);
    expect(back.conditionalFormattings.map((one) => one.ref)).toEqual([
      'A1:A5',
    ]);
  });

  it('turns down a chunk put there whole, which it need not (known)', async () => {
    // Both libraries read one chunk out of this, so the number is not
    // really in doubt — but compat cannot yet tell this apart from the
    // adds that do move things, so it refuses. ExcelJS takes it. A
    // known over-refusal, older than this guard; written out and read
    // again it goes. See apps/docs/migration.md.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: ['1'],
          priority: 1,
          style: {},
        },
        { type: 'iconSet', iconSet: '3Stars' },
      ],
    } as never);
    expect(ws.conditionalFormattings).toHaveLength(1);
    expect(() => ws.removeConditionalFormatting(0)).toThrow(
      /cannot remove the conditional formatting by its place/u,
    );
    const again = new Workbook();
    await again.xlsx.load(await wb.xlsx.writeBuffer());
    const back = again.getWorksheet('S')!;
    back.removeConditionalFormatting(0);
    expect(back.conditionalFormattings).toEqual([]);
  });

  it('takes a place on a sheet whose 2010 rule stands on its own', async () => {
    // The common way round: the added 2010 rule names cells no 2007
    // element does, so it stands last in both and the numbers agree.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addConditionalFormatting({
      ref: 'A1:A5',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
  });

  it('counts on after the only 2007 element has gone', async () => {
    // Taking the only 2007 element away switches the branch ExcelJS
    // groups by, so the two 2010 elements that stood apart **could**
    // come together. In a file compat wrote they do not — each is its
    // own `<x14:conditionalFormatting>` and stays one chunk — so the
    // next number still names what it named, and the removal goes
    // ahead with the same result as ExcelJS (4.4.0, measured
    // 2026-12-18). The file shape where it really does move is the
    // test below.
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 5; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'C1:C5',
      rules: [
        { type: 'expression', formulae: ['C1>1'], priority: 1, style: {} },
      ],
    } as never);
    for (const set of ['3Stars', '3Triangles'])
      sheet.addConditionalFormatting({
        ref: 'A1:A5',
        rules: [{ type: 'iconSet', iconSet: set }],
      } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(3);
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'A1:A5',
      'A1:A5',
    ]);
    ws.removeConditionalFormatting(0);
    expect(
      ws.conditionalFormattings.map((one) => one.rules[0]!.iconSet),
    ).toEqual(['3Triangles']);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      '3Stars',
    );
  });

  it('clears every chunk when given no number', async () => {
    // Anything that is not a number and not a function takes them all,
    // which is ExcelJS's own `else` branch — an object or a ref string
    // included, however much they look like they name one.
    for (const given of [undefined, 'A1:A5', {}]) {
      const wb = await held();
      const ws = wb.getWorksheet('S')!;
      ws.removeConditionalFormatting(given as never);
      expect(ws.conditionalFormattings).toEqual([]);
    }
  });

  it('carries it through a row going in and a row coming out', async () => {
    const wb = await held();
    const ws = wb.getWorksheet('S')!;
    ws.spliceRows(2, 0, [] as never);
    expect(ws.conditionalFormattings[0]!.ref).toBe('A1:A6');
    const grown = await partOf(wb, 'xl/worksheets/sheet1.xml');
    // A `3Stars` set is one Excel 2007 cannot spell, so it is written in
    // the sheet's `<extLst>` alone (above, "Excel 2007이 적지 못하는
    // 아이콘 집합"): that half is the one that has to follow.
    expect(grown).not.toContain('<conditionalFormatting');
    expect(grown).toMatch(/<xm:sqref>A1:A6<\/xm:sqref>/u);
    const shrunk = await held();
    const sheet2 = shrunk.getWorksheet('S')!;
    sheet2.spliceRows(2, 1);
    expect(sheet2.conditionalFormattings[0]!.ref).toBe('A1:A4');
    expect(await partOf(shrunk, 'xl/worksheets/sheet1.xml')).toMatch(
      /<xm:sqref>A1:A4<\/xm:sqref>/u,
    );
  });

  it('puts a second one beside the one the file holds', async () => {
    const wb = await held();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'E1:E5',
      rules: [{ type: 'iconSet', iconSet: '5Boxes' }],
    } as never);
    const sheet = await partOf(wb, 'xl/worksheets/sheet1.xml');
    // The ones the file holds are written back as they were read, and
    // the new one joins the list the file already had.
    expect(sheet).toContain('<x14:iconSet iconSet="3Stars">');
    expect(sheet).toContain('<x14:iconSet iconSet="5Boxes">');
    expect(sheet).toContain('<xm:sqref>A1:A5</xm:sqref>');
    expect(sheet).toContain('<xm:sqref>E1:E5</xm:sqref>');
    // Each names a rule of its own.
    const ids = [...sheet!.matchAll(/<x14:cfRule [^>]*id="([^"]*)"/gu)].map(
      (one) => one[1],
    );
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids).toHaveLength(3);
  });
});

describe('the style fields Excel’s dialog does not offer', () => {
  it('writes them as ExcelJS does, and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'x';
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'expression',
          formulae: ['TRUE()'],
          style: {
            font: { name: 'Comic Sans MS', size: 20, bold: true },
            alignment: {
              horizontal: 'center',
              vertical: 'top',
              wrapText: true,
            },
            protection: { locked: false },
          },
        },
      ],
    } as never);
    // The same bytes ExcelJS writes (4.4.0, 2026-12-03).
    expect(await partOf(wb, 'xl/styles.xml')).toContain(
      '<dxfs count="1"><dxf><font><b/><sz val="20"/>' +
        '<name val="Comic Sans MS"/></font>' +
        '<alignment horizontal="center" vertical="top" wrapText="1"/>' +
        '<protection locked="0"/></dxf></dxfs>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(
      back.getWorksheet('S')!.conditionalFormattings[0]!.rules[0]!['style'],
    ).toEqual({
      font: { bold: true, size: 20, name: 'Comic Sans MS' },
      alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
      protection: { locked: false },
    });
  });
});

describe('the colour a gradient rule paints with', () => {
  const ruleWith = (argb: string) => ({
    ref: 'A1:A3',
    rules: [
      {
        type: 'expression',
        formulae: ['TRUE()'],
        style: {
          fill: {
            type: 'gradient',
            stops: [{ position: 0, color: { argb } }],
          },
        },
      },
    ],
  });

  it('spells a stop colour as the file does, and turns down one it cannot', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    // Short and hashed spellings are the file's `AARRGGBB` once read
    // back, as a pattern fill's colour has always been.
    for (const argb of ['FF0000', '#FF0000']) {
      ws.addConditionalFormatting(ruleWith(argb) as never);
      const rules = ws.conditionalFormattings.at(-1)!.rules;
      expect(rules[0]!['style']).toEqual({
        fill: {
          type: 'gradient',
          stops: [{ position: 0, color: { argb: 'FFFF0000' } }],
        },
      });
    }
    // One Excel could not read is turned down, and nothing is added.
    const before = ws.conditionalFormattings.length;
    expect(() =>
      ws.addConditionalFormatting(ruleWith('NOPE') as never),
    ).toThrow(/use RRGGBB or AARRGGBB/);
    expect(ws.conditionalFormattings.length).toBe(before);
  });
});

describe('adding conditional formatting', () => {
  // The rule is the ExcelJS README's (MIT, see NOTICE).
  it('writes the README’s checkerboard as ExcelJS writes it', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.addConditionalFormatting({
      ref: 'A1:E7',
      rules: [
        {
          type: 'expression',
          formulae: ['MOD(ROW()+COLUMN(),2)=0'],
          style: { fill: green },
        },
      ],
    });
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain(
      '<conditionalFormatting sqref="A1:E7"><cfRule type="expression" dxfId="0" priority="1">' +
        '<formula>MOD(ROW()+COLUMN(),2)=0</formula></cfRule></conditionalFormatting>',
    );
    // Excel writes a solid conditional fill into the `bgColor` of the dxf
    // and leaves `patternType` off; ExcelJS writes `patternType="solid"`
    // beside it, which Excel reads the same way (measured 4.4.0).
    expect(await partOf(wb, 'xl/styles.xml')).toContain(
      '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FF00FF00"/>' +
        '</patternFill></fill></dxf></dxfs>',
    );
  });

  it('covers several ranges from one ref', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.addConditionalFormatting({
      ref: 'A1:A3 C1:C3',
      rules: [
        { type: 'expression', formulae: ['A1>2'], style: { fill: green } },
      ],
    });
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain(
      '<conditionalFormatting sqref="A1:A3 C1:C3">',
    );
    expect(wb.getWorksheet('S')!.conditionalFormattings[0]!.ref).toBe(
      'A1:A3 C1:C3',
    );
  });

  it('writes a rule for each call, as ExcelJS does', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    for (const formula of ['A1>2', 'A1>3'])
      ws.addConditionalFormatting({
        ref: 'A1:A7',
        rules: [
          { type: 'expression', formulae: [formula], style: { fill: green } },
        ],
      });
    // Two calls over the same cells are two `<conditionalFormatting>`
    // elements, there as here, and two entries of the model.
    const xml = (await partOf(wb, 'xl/worksheets/sheet1.xml'))!;
    expect(xml.match(/<conditionalFormatting /g)).toHaveLength(2);
    expect(ws.conditionalFormattings).toHaveLength(2);
    expect(ws.conditionalFormattings.map((g) => g.rules[0]!.priority)).toEqual([
      1, 2,
    ]);
  });

  it('writes the rules in the order their numbers ask for', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'expression',
          priority: 5,
          formulae: ['A1>1'],
          style: { fill: green },
        },
        {
          type: 'expression',
          priority: 2,
          formulae: ['A1>2'],
          style: { fill: green },
        },
      ],
    });
    // ExcelJS writes the numbers it was given (5 and 2) and leaves the
    // order of the array alone; Excel applies 2 first. The core numbers
    // the rules itself, so compat writes them in the order the numbers
    // ask for (measured 4.4.0, 2026-11-27).
    const xml = (await partOf(wb, 'xl/worksheets/sheet1.xml'))!;
    expect(xml).toContain(
      '<cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;2</formula></cfRule>' +
        '<cfRule type="expression" dxfId="0" priority="2"><formula>A1&gt;1</formula></cfRule>',
    );
  });

  it('applies the rules of a later call later, whatever their numbers', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'expression',
          priority: 5,
          formulae: ['A1>1'],
          style: { fill: green },
        },
      ],
    });
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'expression',
          priority: 1,
          formulae: ['A1>2'],
          style: { fill: green },
        },
      ],
    });
    // ExcelJS's numbers are the sheet's, so the second call wins there
    // (it wrote 5 then 1, and Excel applies 1 first). The core numbers
    // rules as they are added, so here the first call still wins
    // (measured 4.4.0, 2026-11-27, and said in apps/docs/migration.md).
    const xml = (await partOf(wb, 'xl/worksheets/sheet1.xml'))!;
    expect(xml).toContain(
      '<cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;1</formula>',
    );
    expect(xml).toContain(
      '<cfRule type="expression" dxfId="0" priority="2"><formula>A1&gt;2</formula>',
    );
  });

  it('reads back every kind of rule it wrote', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'cellIs',
          operator: 'between',
          formulae: [2, 5],
          style: { font: { bold: true, color: { argb: 'FFFF0000' } } },
        },
        { type: 'containsText', text: 'x', style: { fill: green } },
        {
          type: 'top10',
          rank: 3,
          percent: false,
          bottom: true,
          style: { fill: green },
        },
        { type: 'aboveAverage', aboveAverage: false, style: { fill: green } },
        {
          type: 'colorScale',
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
        },
        {
          type: 'iconSet',
          iconSet: '3TrafficLights1',
          showValue: false,
          reverse: true,
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33 },
            { type: 'percent', value: 67 },
          ],
        },
        {
          type: 'dataBar',
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: { argb: 'FF638EC6' },
        },
      ],
    });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const rules = back.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    expect(rules.map((rule) => rule.type)).toEqual([
      'cellIs',
      'containsText',
      'top10',
      'aboveAverage',
      'colorScale',
      'iconSet',
      'dataBar',
    ]);
    expect(rules[0]).toEqual({
      type: 'cellIs',
      operator: 'between',
      priority: 1,
      formulae: ['2', '5'],
      style: { font: { bold: true, color: { argb: 'FFFF0000' } } },
    });
    expect(rules[1]).toMatchObject({
      // ExcelJS writes neither the `text` nor the `operator` attribute and
      // leaves the text inside the formula only; the core writes both, so
      // what compat reads says what the rule looks for.
      operator: 'containsText',
      text: 'x',
    });
    expect(rules[3]).toMatchObject({ aboveAverage: false });
    expect(rules[4]).toMatchObject({
      cfvo: [{ type: 'min' }, { type: 'max' }],
      color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
    });
    expect(rules[6]).toMatchObject({ color: { argb: 'FF638EC6' } });
  });

  it('leaves the file as it was when a rule is turned down', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        { type: 'expression', formulae: ['A1>2'], style: { fill: green } },
      ],
    });
    const before = await partOf(wb, 'xl/worksheets/sheet1.xml');
    const styles = await partOf(wb, 'xl/styles.xml');
    expect(() =>
      ws.addConditionalFormatting({
        ref: 'B1:B7',
        rules: [
          { type: 'expression', formulae: ['B1>2'], style: { fill: green } },
          { type: 'gradient', style: { fill: green } },
        ],
      }),
    ).toThrow(/does not support `gradient`/);
    // The whole plan is made before a rule is written, so the first rule
    // of a refused call leaves no `<conditionalFormatting>` behind and no
    // differential format in the styles.
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toBe(before);
    expect(await partOf(wb, 'xl/styles.xml')).toBe(styles);
  });

  it('paints the dates of a stretch of time, as ExcelJS writes one', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = new Date(Date.UTC(2026, 0, 2));
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'timePeriod',
          timePeriod: 'today',
          style: { font: { bold: true } },
        },
        // A rule that says what to work out is written with that.
        {
          type: 'timePeriod',
          timePeriod: 'lastMonth',
          formulae: ['MONTH(A1)=1'],
          style: { font: { bold: true } },
        },
      ],
    });
    const xml = await partOf(wb, 'xl/worksheets/sheet1.xml');
    // The formula ExcelJS writes for a rule that gives none, read from
    // the first cell of the range (4.4.0 measured, 2026-12-01).
    expect(xml).toContain(
      '<cfRule type="timePeriod" dxfId="0" priority="1" timePeriod="today">' +
        '<formula>FLOOR(A1,1)=TODAY()</formula></cfRule>',
    );
    expect(xml).toContain(
      '<cfRule type="timePeriod" dxfId="0" priority="2" timePeriod="lastMonth">' +
        '<formula>MONTH(A1)=1</formula></cfRule>',
    );
    // Read back as ExcelJS reads it.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const rules = back.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    expect(rules.map((rule) => [rule.type, rule['timePeriod']])).toEqual([
      ['timePeriod', 'today'],
      ['timePeriod', 'lastMonth'],
    ]);
    // A rule read back is the shape ExcelJS reads: the formula in the
    // list, so it can be given to another sheet as it stands (4.4.0
    // measured, 2026-12-01).
    expect(rules[1]).toMatchObject({
      type: 'timePeriod',
      timePeriod: 'lastMonth',
      formulae: ['MONTH(A1)=1'],
    });
    const copy = back.addWorksheet('Copy');
    copy.addConditionalFormatting({ ref: 'A1:A7', rules: [rules[1]!] });
    expect(copy.conditionalFormattings[0]!.rules[0]!['formulae']).toEqual([
      'MONTH(A1)=1',
    ]);
    // A list that is no list, and one formula too many, are named
    // rather than quietly cut to the first letter or the first one.
    for (const formulae of ['A1>0', ['A1>0', 'B1>0']])
      expect(() =>
        ws.addConditionalFormatting({
          ref: 'C1',
          rules: [
            {
              type: 'timePeriod',
              timePeriod: 'today',
              formulae,
              style: { font: { bold: true } },
            } as never,
          ],
        }),
      ).toThrow(/formulae must be an array|reads 1 formula/);
    // A stretch of time Excel does not know is named and refused.
    expect(() =>
      ws.addConditionalFormatting({
        ref: 'B1',
        rules: [
          {
            type: 'timePeriod',
            timePeriod: 'whenever',
            style: { font: { bold: true } },
          },
        ],
      }),
    ).toThrow(/timePeriod must be one of/);
  });
});

describe('a sheet read back from a file', () => {
  it('keeps a formula threshold and which way a value on it goes', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        {
          type: 'iconSet',
          iconSet: '3Arrows',
          cfvo: [
            { type: 'percent', value: 0 },
            { type: 'percent', value: 33, gte: false },
            { type: 'formula', value: '$E$1' },
          ],
        },
      ],
    });
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toContain(
      '<cfvo type="percent" val="0"/><cfvo type="percent" val="33" gte="0"/>' +
        '<cfvo type="formula" val="$E$1"/>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.conditionalFormattings[0]!.rules[0]!;
    // ExcelJS drops `gte` and reads the formula as `NaN`, which it then
    // writes into the file as `val="NaN"` (measured 4.4.0, 2026-11-27).
    expect(read['cfvo']).toEqual([
      { type: 'percent', value: 0 },
      { type: 'percent', value: 33, gte: false },
      { type: 'formula', value: '$E$1' },
    ]);
    // What was read goes straight back in.
    const copy = new Workbook();
    const into = copy.addWorksheet('S');
    into.getCell('A1').value = 1;
    expect(() =>
      into.addConditionalFormatting(
        JSON.parse(
          JSON.stringify(back.getWorksheet('S')!.conditionalFormattings[0]),
        ) as never,
      ),
    ).not.toThrow();
    expect(await partOf(copy, 'xl/worksheets/sheet1.xml')).toContain(
      '<cfvo type="formula" val="$E$1"/>',
    );
  });
});

describe('removing conditional formatting', () => {
  it('takes every rule off the sheet', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addConditionalFormatting({
      ref: 'A1:A7',
      rules: [
        { type: 'expression', formulae: ['A1>2'], style: { fill: green } },
      ],
    });
    ws.addConditionalFormatting({
      ref: 'C1:C3 E1:E3',
      rules: [
        { type: 'expression', formulae: ['C1>2'], style: { fill: green } },
      ],
    });
    ws.removeConditionalFormatting();
    expect(ws.conditionalFormattings).toEqual([]);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      '<conditionalFormatting',
    );
  });

  it('takes the one a number names, as ExcelJS splices its array', () => {
    // Measured on ExcelJS 4.4.0 with three formattings (2026-11-29):
    // `1` takes the second, `-1` the last, `9` nothing, `1.7` the
    // second, and `NaN` the first — `Array.prototype.splice` throughout.
    const three = () => {
      const ws = sheet().getWorksheet('S')!;
      for (const ref of ['A1:A2', 'B1:B2', 'C1:C2'])
        ws.addConditionalFormatting({
          ref,
          rules: [
            {
              type: 'expression',
              formulae: ['TRUE()'],
              style: { fill: green },
            },
          ],
        });
      return ws;
    };
    const left = (given: number): string => {
      const ws = three();
      ws.removeConditionalFormatting(given);
      return ws.conditionalFormattings.map((one) => one.ref).join('|');
    };
    expect([1, -1, 9, 1.7, NaN].map(left)).toEqual([
      'A1:A2|C1:C2',
      'A1:A2|B1:B2',
      'A1:A2|B1:B2|C1:C2',
      'A1:A2|C1:C2',
      'B1:B2|C1:C2',
    ]);
    // Two formattings over the same cells are told apart, which taking
    // them off by their cells could not do.
    const ws = three();
    ws.addConditionalFormatting({
      ref: 'A1:A2',
      rules: [
        { type: 'expression', formulae: ['FALSE()'], style: { fill: green } },
      ],
    });
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings.map((one) => one.rules[0]!.type)).toEqual([
      'expression',
      'expression',
      'expression',
    ]);
    expect(ws.conditionalFormattings).toHaveLength(3);
  });

  it('keeps what a filter says yes to, and asks it all before anything goes', async () => {
    const wb = sheet();
    const ws = wb.getWorksheet('S')!;
    for (const ref of ['A1:A2', 'B1:B2', 'C1:C2'])
      ws.addConditionalFormatting({
        ref,
        rules: [
          { type: 'expression', formulae: ['TRUE()'], style: { fill: green } },
        ],
      });
    // ExcelJS runs its array through `filter`, so what the function says
    // yes to **stays** (measured 4.4.0, 2026-11-29), and it is given the
    // formatting, where it is and the whole list.
    // Nothing of the callback is written out: its parameters are the
    // formatting, where it is and the whole list, as ExcelJS's own code
    // writes them (`tsc --strict` would say so otherwise).
    const seen: [string, number, number][] = [];
    ws.removeConditionalFormatting((one, at, all) => {
      seen.push([one.ref, at, all.length]);
      return one.ref !== 'B1:B2';
    });
    expect(seen).toEqual([
      ['A1:A2', 0, 3],
      ['B1:B2', 1, 3],
      ['C1:C2', 2, 3],
    ]);
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'A1:A2',
      'C1:C2',
    ]);
    // A filter that throws leaves the sheet as it was, to the byte.
    const before = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(() =>
      ws.removeConditionalFormatting(() => {
        throw new Error('no');
      }),
    ).toThrow('no');
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toBe(before);
  });

  it('names the element of the file, not the place in its own list', async () => {
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const made = sheet();
    for (const ref of ['A1:A3', 'B1:B3'])
      made.getWorksheet('S')!.addConditionalFormatting({
        ref,
        rules: [
          { type: 'expression', formulae: ['TRUE()'], style: { fill: green } },
        ],
      });
    // A1:A3's rule written under markup compat does not read: the
    // element is still the file's first, and holds no rule compat can
    // show, so compat's list begins at the second.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                /<conditionalFormatting sqref="A1:A3">(.*?)<\/conditionalFormatting>/s,
                `<conditionalFormatting sqref="A1:A3" xmlns:mc="${MC}">` +
                  '<mc:AlternateContent><mc:Choice Requires="x14">$1' +
                  '</mc:Choice></mc:AlternateContent></conditionalFormatting>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['B1:B3']);
    ws.removeConditionalFormatting(0);
    const written = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(written).toContain('sqref="A1:A3"');
    expect(written).not.toContain('sqref="B1:B3"');
  });

  it('counts an Excel 2010 formatting of its own, and will not remove it', async () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const made = sheet();
    made.getWorksheet('S')!.addConditionalFormatting({
      ref: 'A1:A2',
      rules: [
        { type: 'expression', formulae: ['TRUE()'], style: { fill: green } },
      ],
    });
    // A rule Excel 2007 cannot spell is a formatting of its own in
    // ExcelJS's array, so a number would name someone else's there.
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="iconSet" priority="2" id="{1}"/>' +
                  '<xm:sqref>C1:C2</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    // The 2010 rule is a formatting of its own in ExcelJS's array, and
    // in compat's: it comes after the sheet's own one.
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual([
      'A1:A2',
      'C1:C2',
    ]);
    expect(ws.conditionalFormattings[1]!.rules).toEqual([
      { type: 'iconSet', priority: 2, x14Id: '{1}', cfvo: [] },
    ]);
    // Its own one still goes by its place.
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['C1:C2']);
    // The 2010 one goes by its place too, as it does in ExcelJS.
    ws.removeConditionalFormatting(0);
    expect(ws.conditionalFormattings).toEqual([]);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      'x14:conditionalFormatting',
    );
  });

  it('takes a 2010 formatting of its own by a filter', async () => {
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    for (const col of ['A', 'C'])
      for (let row = 1; row <= 3; row++) sheet.getCell(col + row).value = row;
    sheet.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{ type: 'iconSet', iconSet: '3Stars' }],
    } as never);
    sheet.addConditionalFormatting({
      ref: 'C1:C3',
      rules: [{ type: 'iconSet', iconSet: '3Triangles' }],
    } as never);
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings).toHaveLength(2);
    // ExcelJS's filter keeps what it says yes to; the rest goes.
    ws.removeConditionalFormatting(
      ((one: { ref: string }) => one.ref === 'A1:A3') as never,
    );
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['A1:A3']);
    const left = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(left).toContain('<xm:sqref>A1:A3</xm:sqref>');
    expect(left).not.toContain('<xm:sqref>C1:C3</xm:sqref>');
    expect(left).toContain('3Stars');
    expect(left).not.toContain('3Triangles');
  });
});

describe('a data bar', () => {
  const bar = (more: object) => ({
    type: 'dataBar',
    cfvo: [{ type: 'min' }, { type: 'max' }],
    color: { argb: 'FF638EC6' },
    ...more,
  });
  const written = async (more: object) => {
    const wb = new Workbook();
    wb.addWorksheet('S').addConditionalFormatting({
      ref: 'A1:A3',
      rules: [bar(more) as never],
    });
    return { wb, xml: (await partOf(wb, 'xl/worksheets/sheet1.xml'))! };
  };

  it('is written as ExcelJS writes it, both halves of it', async () => {
    const { xml } = await written({});
    // ExcelJS 4.4.0 gives its bars these lengths; Excel 2007's own are 10
    // and 90, and show a bar where the lowest value is.
    expect(xml).toContain(
      '<x14:dataBar minLength="0" maxLength="100">' +
        '<x14:cfvo type="min"/><x14:cfvo type="max"/>',
    );
    const id = /<x14:id>([^<]+)</u.exec(xml)![1]!;
    expect(xml).toContain(`<x14:cfRule type="dataBar" id="${id}">`);
    // And this one in Excel 2007's words alone.
    expect((await written({ gradient: true })).xml).not.toContain('x14');
  });

  it('carries what Excel 2010 draws, and reads it back', async () => {
    const all = {
      gradient: false,
      minLength: 10,
      maxLength: 90,
      showValue: false,
      border: true,
      borderColor: { argb: 'FF112233' },
      negativeBarColorSameAsPositive: false,
      negativeFillColor: { argb: 'FFFF0000' },
      negativeBarBorderColorSameAsPositive: false,
      negativeBorderColor: { argb: 'FF00FF00' },
      axisPosition: 'middle',
      axisColor: { theme: 1 },
      direction: 'rightToLeft',
    };
    const { wb } = await written(all);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const [read] = back.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    expect(read).toMatchObject(all);
    // What was read goes on another sheet as it stands.
    const other = back.addWorksheet('Other');
    other.addConditionalFormatting({ ref: 'B1:B3', rules: [read as never] });
    const { x14Id: _, ...same } = read as Record<string, unknown>;
    expect(other.conditionalFormattings[0]!.rules[0]).toMatchObject(same);
  });

  it('says what ExcelJS leaves for Excel to guess', async () => {
    const { xml } = await written({
      gradient: true,
      negativeBarColorSameAsPositive: true,
      axisPosition: 'auto',
      border: true,
      axisColor: { argb: 'FF000000' },
    });
    expect(xml).toContain(
      '<x14:dataBar minLength="0" maxLength="100" border="1" ' +
        'negativeBarColorSameAsPositive="1">' +
        '<x14:cfvo type="min"/><x14:cfvo type="max"/>' +
        '<x14:borderColor auto="1"/><x14:axisColor rgb="FF000000"/>',
    );
  });

  it('takes the ends Excel calls automatic', async () => {
    const { wb, xml } = await written({
      cfvo: [{ type: 'autoMin' }, { type: 'autoMax' }],
    });
    expect(xml).toContain('<cfvo type="min"/><cfvo type="max"/>');
    expect(
      wb.getWorksheet('S')!.conditionalFormattings[0]!.rules[0]!['cfvo'],
    ).toEqual([{ type: 'autoMin' }, { type: 'autoMax' }]);
  });

  it('goes whole when it is removed', async () => {
    const { wb } = await written({});
    wb.getWorksheet('S')!.removeConditionalFormatting(0);
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).not.toContain(
      'dataBar',
    );
  });
});

describe('the Excel 2010 conditional formats of a file ExcelJS wrote', () => {
  // The bytes ExcelJS 4.4.0 writes for
  //   rules: [{ type: 'iconSet', iconSet: '3Stars', cfvo: […] },
  //           { type: 'dataBar', cfvo: [{min},{max}] }]
  // over A1:A3 — the icon set goes to the `<extLst>` alone, the data
  // bar is written twice and the two halves are linked by `<x14:id>`.
  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
  const ICON = '{2B92C0D4-8E8E-45C2-B88D-AEE6130F2508}';
  const BAR = '{1EDD751D-C7C3-4634-86C8-224C1F95B541}';

  async function loaded(): Promise<Workbook> {
    const made = new Workbook();
    const ws = made.addWorksheet('S');
    for (let row = 1; row <= 3; row++) ws.getCell('A' + row).value = row;
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'dataBar',
          // Written without a 2010 half, which is put in below.
          gradient: true,
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: { argb: 'FF638EC6' },
        },
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<dataBar>',
                `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
                  `<x14:id>${BAR}</x14:id></ext></extLst><dataBar>`,
              )
              .replace(
                '</worksheet>',
                `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
                  '<x14:conditionalFormattings>' +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  `<x14:cfRule type="iconSet" priority="1" id="${ICON}">` +
                  '<x14:iconSet iconSet="3Stars">' +
                  '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo>' +
                  '<x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>' +
                  '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo>' +
                  '</x14:iconSet></x14:cfRule>' +
                  `<x14:cfRule type="dataBar" id="${BAR}">` +
                  '<x14:dataBar minLength="0" maxLength="100">' +
                  '<x14:cfvo type="min"/><x14:cfvo type="max"/>' +
                  '</x14:dataBar></x14:cfRule>' +
                  '<xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting>' +
                  '</x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    return wb;
  }

  it('reads the icon set beside the data bar, as ExcelJS does', async () => {
    const wb = await loaded();
    const formats = wb.getWorksheet('S')!.conditionalFormattings;
    expect(formats.length).toBe(1);
    expect(formats[0]!.ref).toBe('A1:A3');
    const [bar, icons] = formats[0]!.rules;
    // The data bar's 2010 half says what the 2007 markup has no room
    // for, and ExcelJS hands both back as one rule (4.4.0, 2026-12-03).
    expect(bar).toMatchObject({
      type: 'dataBar',
      x14Id: BAR,
      minLength: 0,
      maxLength: 100,
      border: false,
      gradient: true,
      // The schema's defaults, which ExcelJS does not all share: it
      // says `true` for the first of these (MS-XLSX `CT_DataBar`).
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: true,
      showValue: true,
    });
    // The icon set is in the `<extLst>` alone: Excel 2007 has no name
    // for `3Stars`. It used to make the whole list throw.
    expect(icons).toEqual({
      type: 'iconSet',
      priority: 1,
      x14Id: ICON,
      iconSet: '3Stars',
      reverse: false,
      showValue: true,
      cfvo: [
        { type: 'percent', value: 0 },
        { type: 'percent', value: 33 },
        { type: 'percent', value: 67 },
      ],
    });
  });

  it('takes the data bar’s thresholds from its 2010 half', async () => {
    const wb = await loaded();
    const [bar] = wb.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    // The 2007 half writes thresholds a reader that knows no better can
    // use; where there is a 2010 half, those are the rule's (MS-XLSX
    // `CT_DataBar`). Both say min/max here, so the test that tells them
    // apart is the one below.
    expect(bar!['cfvo']).toEqual([{ type: 'min' }, { type: 'max' }]);
  });

  it('prefers the 2010 thresholds and colours over the 2007 ones', async () => {
    const made = new Workbook();
    const ws = made.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [
        {
          type: 'dataBar',
          // Written without a 2010 half, which is put in below.
          gradient: true,
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: { argb: 'FF638EC6' },
        },
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<dataBar>',
                '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' +
                  `xmlns:x14="${X14}"><x14:id>{C}</x14:id></ext></extLst><dataBar>`,
              )
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="dataBar" id="{C}">' +
                  '<x14:dataBar minLength="0" maxLength="100">' +
                  '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>' +
                  '<x14:negativeFillColor rgb="FFFF0000"/>' +
                  '<x14:axisColor rgb="FF000000"/>' +
                  '</x14:dataBar></x14:cfRule>' +
                  '<xm:sqref>A1:A3</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const [bar] = wb.getWorksheet('S')!.conditionalFormattings[0]!.rules;
    // The 2007 half says min/max for a reader that knows no better; the
    // rule's own thresholds are the 2010 ones (MS-XLSX `CT_DataBar`).
    expect(bar!['cfvo']).toEqual([{ type: 'autoMin' }, { type: 'autoMax' }]);
    expect(bar!['negativeFillColor']).toEqual({ argb: 'FFFF0000' });
    expect(bar!['axisColor']).toEqual({ argb: 'FF000000' });
    expect(bar!['minLength']).toBe(0);
  });

  it('refuses to remove a group that is partly an Excel 2010 rule', async () => {
    const made = sheet();
    made.getWorksheet('S')!.addConditionalFormatting({
      ref: 'B1:B3',
      rules: [
        { type: 'expression', formulae: ['TRUE()'], style: { fill: green } },
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="iconSet" priority="2" id="{9}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<xm:sqref>B1:B3</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    // One group over B1:B3, holding both rules.
    expect(ws.conditionalFormattings.map((one) => one.ref)).toEqual(['B1:B3']);
    expect(ws.conditionalFormattings[0]!.rules.map((r) => r.type)).toEqual([
      'expression',
      'iconSet',
    ]);
    // Both halves go at once, the 2007 element and the 2010 format
    // beside it — ExcelJS takes the group as readily (4.4.0, measured
    // 2026-12-16).
    ws.removeConditionalFormatting(0);
    expect(wb.getWorksheet('S')!.conditionalFormattings).toEqual([]);
    const after = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(after).not.toContain('<conditionalFormatting');
    expect(after).not.toContain('x14:conditionalFormatting');
  });

  it('removes a group of its own over the cells another 2010 rule is on', async () => {
    const made = sheet();
    const ws0 = made.getWorksheet('S')!;
    // Two groups over the same cells: the Excel 2010 rule joins the
    // **last** of them, as ExcelJS's ref map is last-wins (4.4.0,
    // measured on this very file, 2026-12-17).
    ws0.addConditionalFormatting({
      ref: 'B1:B3',
      rules: [
        { type: 'expression', formulae: ['TRUE()'], style: { fill: green } },
      ],
    });
    ws0.addConditionalFormatting({
      ref: 'B1:B3',
      rules: [
        { type: 'expression', formulae: ['FALSE()'], style: { fill: green } },
      ],
    });
    const given = repack(
      new Uint8Array((await made.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/worksheets/sheet1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '</worksheet>',
                `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                  '<x14:cfRule type="iconSet" priority="9" id="{Z}">' +
                  '<x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
                  '<xm:sqref>B1:B3</xm:sqref>' +
                  '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    expect(ws.conditionalFormattings.map((one) => one.rules.length)).toEqual([
      1, 2,
    ]);
    // The 2010 rule landed in the second, so taking that one takes
    // both halves and leaves the sheet's own first group — the same
    // thing ExcelJS does with this file (measured 2026-12-17).
    ws.removeConditionalFormatting(1);
    const left = wb.getWorksheet('S')!.conditionalFormattings;
    expect(left.length).toBe(1);
    expect(left[0]!.rules.map((r) => r.type)).toEqual(['expression']);
    // And the plain one goes too.
    ws.removeConditionalFormatting(0);
    expect(wb.getWorksheet('S')!.conditionalFormattings).toEqual([]);
  });

  it('writes the Excel 2010 markup back as it stands', async () => {
    const wb = await loaded();
    // Reading says nothing about writing: the `<extLst>` is kept.
    const written = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(written).toContain('<x14:iconSet iconSet="3Stars">');
    expect(written).toContain(`<x14:cfRule type="dataBar" id="${BAR}">`);
    expect(written).toContain('<xm:f>33</xm:f>');
  });
});
