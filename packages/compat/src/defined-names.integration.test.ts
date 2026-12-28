/**
 * A workbook's defined names through the compat surface, against what
 * ExcelJS 4.4.0 answered and wrote for the same code (measured
 * 2026-12-01).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

/** What a written workbook says about its names. */
async function namesOf(wb: Workbook): Promise<string> {
  const written = partOf(
    new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    'xl/workbook.xml',
  )!;
  return /<definedNames>.*?<\/definedNames>/s.exec(written)?.[0] ?? '';
}

/** The same file with the names ExcelJS cannot say added to it. */
function assorted(bytes: Uint8Array): Uint8Array {
  return repack(bytes, {
    'xl/workbook.xml': (part) =>
      new TextEncoder().encode(
        new TextDecoder()
          .decode(part)
          .replace(
            '</definedNames>',
            '<definedName name="rate">0.07</definedName>' +
              '<definedName name="scoped" localSheetId="1">Other!$A$1</definedName>' +
              '<definedName name="shy" hidden="1">Data!$D$4</definedName>' +
              '<definedName name="fn">OFFSET(Data!$A$1,1,1)</definedName>' +
              '</definedNames>',
          ),
      ),
  });
}

function book(): Workbook {
  const wb = new Workbook();
  wb.addWorksheet('Data').getCell('A1').value = 1;
  wb.addWorksheet('Other');
  return wb;
}

describe('defined names', () => {
  it('answers what ExcelJS answers for the same adds', () => {
    const wb = book();
    const names = wb.definedNames;
    const model = (run: () => void) => {
      run();
      return JSON.stringify(names.model);
    };
    // Each of these is the string ExcelJS 4.4.0 gave for the same calls.
    expect(model(() => names.add('Data!$A$1', 'one'))).toBe(
      '[{"name":"one","ranges":["Data!$A$1"]}]',
    );
    expect(model(() => names.add('Data!$A$2', 'one'))).toBe(
      '[{"name":"one","ranges":["Data!$A$1:$A$2"]}]',
    );
    expect(model(() => names.add('Data!$B$2', 'one'))).toBe(
      '[{"name":"one","ranges":["Data!$A$1:$A$2","Data!$B$2"]}]',
    );
    expect(model(() => names.add('Other!$A$1', 'one'))).toBe(
      '[{"name":"one","ranges":["Data!$A$1:$A$2","Data!$B$2","Other!$A$1"]}]',
    );
    expect(model(() => names.add('Data!$A$1', 'one'))).toBe(
      '[{"name":"one","ranges":["Data!$A$1:$A$2","Data!$B$2","Other!$A$1"]}]',
    );
  });

  it('writes the names ExcelJS writes, and reads them back the same', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'one');
    wb.definedNames.add('Data!$B$2:$C$3', 'block');
    expect(await namesOf(wb)).toBe(
      '<definedNames><definedName name="one">Data!$A$1</definedName>' +
        '<definedName name="block">Data!$B$2:$C$3</definedName></definedNames>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.definedNames.model).toEqual([
      { name: 'one', ranges: ['Data!$A$1'] },
      { name: 'block', ranges: ['Data!$B$2:$C$3'] },
    ]);
  });

  it('keeps the names ExcelJS loses, instead of writing them again', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'one');
    const bytes = assorted(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    // ExcelJS drops the constant, writes the scoped one as a workbook
    // name, loses `hidden`, and mangles the function into
    // `'OFFSET(Data'!$A$1`. compat answers for the ones it can say and
    // leaves the rest of the file alone.
    expect(back.definedNames.model).toEqual([
      { name: 'one', ranges: ['Data!$A$1'] },
      { name: 'scoped', ranges: ['Other!$A$1'] },
      { name: 'shy', ranges: ['Data!$D$4'] },
    ]);
    back.definedNames.add('Data!$A$2', 'one');
    const written = await namesOf(back);
    expect(written).toContain('<definedName name="rate">0.07</definedName>');
    expect(written).toContain(
      '<definedName name="scoped" localSheetId="1">Other!$A$1</definedName>',
    );
    expect(written).toContain('<definedName name="shy" hidden="1">');
    expect(written).toContain(
      '<definedName name="fn">OFFSET(Data!$A$1,1,1)</definedName>',
    );
    expect(written).toContain(
      '<definedName name="one">Data!$A$1:$A$2</definedName>',
    );
  });

  it('moves both of two names spelled alike but for case', async () => {
    const plain = book();
    plain.definedNames.add('Data!$A$2', 'Rate');
    // A file may hold two names of one scope that differ only in case:
    // Excel opens it and holds both (16.115 measured), and ExcelJS
    // moves both when its names are spliced (4.4.0 measured,
    // 2026-12-07). The second is written in here, since nothing in
    // compat's own surface makes one.
    const bytes = repack(
      new Uint8Array(
        (await plain.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      ),
      {
        'xl/workbook.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace(
                '</definedNames>',
                '<definedName name="rate">Data!$A$4</definedName></definedNames>',
              ),
          ),
      },
    );
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    wb.definedNames.spliceRows('Data', 1, 0, 1);
    // Keyed without case, the second name's change took the first
    // one's place in the core and `Rate` stayed on `$A$2`.
    expect(await namesOf(wb)).toBe(
      '<definedNames><definedName name="Rate">Data!$A$3</definedName>' +
        '<definedName name="rate">Data!$A$5</definedName></definedNames>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.xcelljs.names.map((held) => [held.name, held.formula])).toEqual(
      [
        ['Rate', 'Data!$A$3'],
        ['rate', 'Data!$A$5'],
      ],
    );
  });

  it('writes nothing when the model it is given is the one it gave', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1:$A$2', 'one');
    const before = assorted(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    const back = new Workbook();
    await back.xlsx.load(before);
    const held = back.definedNames.model;
    back.definedNames.model = held;
    expect(partOf(before, 'xl/workbook.xml')).toBe(
      partOf(
        new Uint8Array(
          (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
        ),
        'xl/workbook.xml',
      ),
    );
  });

  it('answers for the first of two names that differ only in case', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'rate');
    const bytes = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/workbook.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder().decode(part).replace(
              '</definedNames>',
              '<definedName name="RATE">Data!$B$2</definedName>' +
                // A name over a whole column holds too many cells to
                // answer for, and is left alone like a constant.
                '<definedName name="wide">Data!$A$1:$D$300000</definedName>' +
                '</definedNames>',
            ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.definedNames.model).toEqual([
      { name: 'rate', ranges: ['Data!$A$1'] },
    ]);
  });

  it('leaves every other name alone when one of a model is turned down', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'one');
    const before = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const back = new Workbook();
    await back.xlsx.load(before);
    expect(() => {
      back.definedNames.model = [
        { name: 'fine', ranges: ['Data!$B$2'] },
        { name: 'A1', ranges: ['Data!$C$3'] },
      ];
    }).toThrow(/reads as a cell reference/);
    // A formula the core will not write stops the whole list too, not
    // only a name it will not take.
    expect(() => {
      back.definedNames.model = [
        { name: 'fine', ranges: ['Data!$B$2'] },
        { name: 'bad', ranges: ['\u0000sheet!$A$1'] },
      ];
    }).toThrow(/U\+0000/);
    expect(partOf(before, 'xl/workbook.xml')).toBe(
      partOf(
        new Uint8Array(
          (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
        ),
        'xl/workbook.xml',
      ),
    );
  });

  it('changes the name it read, not the one it was spelled', async () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'Rate');
    const bytes = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/workbook.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace(
                '</definedNames>',
                '<definedName name="rate">Data!$C$1</definedName></definedNames>',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    // Spelled the other way, it is still the first of the two: the one
    // that is read is the one that is changed, and the other stays.
    back.definedNames.add('Data!$B$1', 'rate');
    expect(back.xcelljs.names).toEqual([
      {
        name: 'Rate',
        formula: 'Data!$A$1:$B$1',
        sheet: undefined,
        hidden: false,
      },
      { name: 'rate', formula: 'Data!$C$1', sheet: undefined, hidden: false },
    ]);
  });

  it('writes the names a cell was given, and reads them back as ExcelJS does', async () => {
    const wb = book();
    const ws = wb.getWorksheet('Data')!;
    ws.getCell('A1').name = 'one';
    ws.getCell('B2').names = ['two', 'three'];
    expect(await namesOf(wb)).toBe(
      '<definedNames><definedName name="one">Data!$A$1</definedName>' +
        '<definedName name="two">Data!$B$2</definedName>' +
        '<definedName name="three">Data!$B$2</definedName></definedNames>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('Data')!;
    // What ExcelJS 4.4.0 answered for the same file (measured 2026-12-01).
    expect([read.getCell('A1').names, read.getCell('B2').names]).toEqual([
      ['one'],
      ['two', 'three'],
    ]);
    // A name of a sheet keeps its sheet when a cell is added to it.
    back.xcelljs.setName('scoped', 'Data!$D$4', { sheet: 'Data' });
    read.getCell('D5').addName('scoped');
    expect(await namesOf(back)).toContain(
      '<definedName name="scoped" localSheetId="0">Data!$D$4:$D$5</definedName>',
    );
  });

  it('leaves the names a cell was never in exactly as the file has them', async () => {
    const wb = book();
    const bytes = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/workbook.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace(
                '<sheets>',
                '<definedNames>' +
                  '<definedName name="two">Data!$B$2,Data!$A$2</definedName>' +
                  '<definedName name="loose">Data!B2</definedName>' +
                  '</definedNames><sheets>',
              ),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    back.getWorksheet('Data')!.getCell('C3').name = 'fresh';
    const written = await namesOf(back);
    // Written out again these would be one squared-up block and an
    // absolute reference; nothing asked for either.
    expect(written).toContain(
      '<definedName name="two">Data!$B$2,Data!$A$2</definedName>',
    );
    expect(written).toContain(
      '<definedName name="loose">Data!B2</definedName>',
    );
    expect(written).toContain(
      '<definedName name="fresh">Data!$C$3</definedName>',
    );
  });

  it('keeps the sheet and the hiding of a name a cell is already in', async () => {
    const wb = book();
    wb.xcelljs.setName('LocalRate', 'Data!$A$1', {
      sheet: 'Data',
      hidden: true,
    });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const ws = back.getWorksheet('Data')!;
    // The name it is in and stays in is not written again at all.
    ws.getCell('A1').names = ['LocalRate'];
    expect(back.xcelljs.names).toEqual([
      {
        name: 'LocalRate',
        formula: 'Data!$A$1',
        sheet: 'Data',
        hidden: true,
      },
    ]);
    // Adding a cell to it keeps them too.
    ws.getCell('A2').names = ['LocalRate'];
    expect(await namesOf(back)).toBe(
      '<definedNames><definedName name="LocalRate" localSheetId="0" ' +
        'hidden="1">Data!$A$1:$A$2</definedName></definedNames>',
    );
  });

  it('is in the name of its own sheet, where two sheets have one', async () => {
    const wb = book();
    wb.xcelljs.setName('LocalRate', 'Data!$A$1', { sheet: 'Data' });
    wb.xcelljs.setName('LocalRate', 'Other!$A$1', { sheet: 'Other' });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const other = back.getWorksheet('Other')!;
    // ExcelJS holds one name per spelling and would answer for neither
    // of these on the other sheet; a cell is in its own sheet's name.
    expect(other.getCell('A1').names).toEqual(['LocalRate']);
    other.getCell('A2').addName('LocalRate');
    expect(back.xcelljs.names).toEqual([
      {
        name: 'LocalRate',
        formula: 'Data!$A$1',
        sheet: 'Data',
        hidden: false,
      },
      {
        name: 'LocalRate',
        formula: 'Other!$A$1:$A$2',
        sheet: 'Other',
        hidden: false,
      },
    ]);
  });

  it('keeps a name of a sheet to that sheet', async () => {
    const wb = book();
    wb.xcelljs.setName('scoped', 'Other!$A$1', { sheet: 'Other' });
    wb.definedNames.add('Other!$A$2', 'scoped');
    expect(await namesOf(wb)).toBe(
      '<definedNames><definedName name="scoped" localSheetId="1">' +
        'Other!$A$1:$A$2</definedName></definedNames>',
    );
  });
});
