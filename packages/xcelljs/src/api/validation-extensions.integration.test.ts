import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { Workbook } from './workbook';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';

const rule = (sqref: string, formulas: string[], attributes = 'type="list"') =>
  `<x14:dataValidation ${attributes} allowBlank="1">` +
  formulas
    .map(
      (f, i) => `<x14:formula${i + 1}><xm:f>${f}</xm:f></x14:formula${i + 1}>`,
    )
    .join('') +
  `<xm:sqref>${sqref}</xm:sqref></x14:dataValidation>`;

/** A workbook Excel was measured with: `Form` and `Other` read each other and `Lists`. */
async function book(
  form = [
    rule('D2:D20', ['Lists!$A$2:$A$6']),
    rule('F2:F20', ['Form!G2', 'Lists!$C$2'], 'type="whole"'),
  ],
  other = [
    rule('A1:A10', ['Form!$A$2:$A$6']),
    rule('B1:B10', ['Form!B1'], 'type="whole" operator="greaterThan"'),
  ],
): Promise<Workbook> {
  const wb = new Workbook();
  for (const name of ['Form', 'Lists', 'Other']) {
    const sheet = wb.addSheet(name);
    for (let r = 1; r <= 25; r++) sheet.cell(r, 1).value = r;
  }
  wb.sheet('Form')!.addDataValidation('L2:L20', {
    type: 'list',
    formula1: '$A$2:$A$6',
  });
  const pkg = await OpcPackage.open(await wb.write());
  for (const [n, rules] of [
    [1, form],
    [3, other],
  ] as const) {
    if (rules.length === 0) continue;
    const part = `/xl/worksheets/sheet${n}.xml`;
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part)).replace(
          '</worksheet>',
          `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}">` +
            `<x14:dataValidations count="${rules.length}" xmlns:xm="${XM}">${rules.join('')}</x14:dataValidations>` +
            '</ext></extLst></worksheet>',
        ),
      ),
    );
  }
  return Workbook.read(await pkg.write());
}

/** What the rules of sheet `name` say once written and read back. */
async function said(wb: Workbook, name = 'Form'): Promise<string[]> {
  const read = await Workbook.read(await wb.write());
  return read
    .sheet(name)!
    .dataValidations.map(({ ranges, formula1, formula2 }) =>
      [ranges.join(' '), formula1, formula2].filter(Boolean).join(' | '),
    );
}

/** The markup of sheet `n`. */
async function markup(wb: Workbook, n = 1): Promise<string> {
  const pkg = await OpcPackage.open(await wb.write());
  return utf8Decode(await pkg.read(`/xl/worksheets/sheet${n}.xml`));
}

/** As Excel leaves them (16.115, 2027-01-02). */
describe('data validations reading another sheet', () => {
  it('are read with the others', async () => {
    const wb = await book();
    const form = wb.sheet('Form')!;
    expect(form.cell('D3').dataValidation).toMatchObject({
      type: 'list',
      formula1: 'Lists!$A$2:$A$6',
      allowBlank: true,
    });
    expect(form.dataValidations.map(({ ranges }) => ranges)).toEqual([
      ['L2:L20'],
      ['D2:D20'],
      ['F2:F20'],
    ]);
  });

  it('follow rows of the sheet they read', async () => {
    const wb = await book();
    wb.sheet('Lists')!.insertRows(3);
    expect(await said(wb)).toEqual([
      'L2:L20 | $A$2:$A$6',
      'D2:D20 | Lists!$A$2:$A$7',
      'F2:F20 | Form!G2 | Lists!$C$2',
    ]);
    wb.sheet('Lists')!.deleteRows(2, 6);
    expect((await said(wb))[1]).toBe('D2:D20 | Lists!#REF!');
  });

  it('follow the rows and columns they are on', async () => {
    const wb = await book();
    wb.sheet('Form')!.insertRows(4);
    expect(await said(wb)).toEqual([
      'L2:L21 | $A$2:$A$7',
      'D2:D21 | Lists!$A$2:$A$6',
      'F2:F21 | Form!G2 | Lists!$C$2',
    ]);
    // A rule whose cells come to read apart splits, each part counted.
    expect(await said(wb, 'Other')).toEqual([
      'A1:A10 | Form!$A$2:$A$7',
      'B1:B3 | Form!B1',
      'B4:B10 | Form!B5',
    ]);
    expect(await markup(wb, 3)).toContain('<x14:dataValidations count="3"');
    wb.sheet('Form')!.deleteColumns('D');
    expect(await said(wb)).toEqual([
      'K2:K21 | $A$2:$A$7',
      'E2:E21 | Form!F2 | Lists!$C$2',
    ]);
    wb.sheet('Form')!.deleteColumns('A', 20);
    expect(await markup(wb)).not.toContain('extLst');
  });

  it('go onto copied rows, and not off the sheet', async () => {
    const wb = await book();
    const form = wb.sheet('Form')!;
    form.insertCopiedRows(24, 9);
    expect(form.cell('D24').dataValidation?.formula1).toBe('Lists!$A$2:$A$6');
    expect(form.cell('F24').dataValidation?.formula1).toBe('Form!G24');
    expect(await markup(wb)).toContain('<x14:dataValidations count="4"');
  });

  it('follow a sheet renamed, copied and removed', async () => {
    const wb = await book();
    wb.sheet('Lists')!.name = 'My Lists';
    expect((await said(wb))[1]).toBe("D2:D20 | 'My Lists'!$A$2:$A$6");
    wb.copySheet('Form');
    expect(await said(wb, 'Form (2)')).toEqual([
      'L2:L20 | $A$2:$A$6',
      "D2:D20 | 'My Lists'!$A$2:$A$6",
      "F2:F20 | 'Form (2)'!G2 | 'My Lists'!$C$2",
    ]);
    wb.removeSheet('My Lists');
    expect((await said(wb))[1]).toBe('D2:D20 | #REF!');
  });

  it('are taken off and replaced with the others', async () => {
    const wb = await book();
    const form = wb.sheet('Form')!;
    expect(form.removeDataValidation('D5:D6')).toBe(true);
    form.setDataValidation('D10', {
      type: 'whole',
      operator: 'equal',
      formula1: 1,
    });
    expect(await said(wb)).toEqual([
      'L2:L20 | $A$2:$A$6',
      'D10 | 1',
      'D2:D4 D7:D9 D11:D20 | Lists!$A$2:$A$6',
      'F2:F20 | Form!G2 | Lists!$C$2',
    ]);
    form.removeDataValidations(['D1:D20', 'F1:F20']);
    expect(await markup(wb)).not.toContain('extLst');
  });

  it('are all there again where one cannot be taken off', async () => {
    const wb = await book();
    const form = wb.sheet('Form')!;
    const before = await said(wb);
    // The rule over F counts from F2, which would move.
    expect(() => form.removeDataValidations(['D2:D20', 'F2'])).toThrow(
      /relative to its top-left cell/,
    );
    expect(await said(wb)).toEqual(before);
    form.removeDataValidation('D2:D20');
    expect(await said(wb)).toEqual([before[0], before[2]]);
  });

  it('keep a totals row from moving cells they read', async () => {
    const wb = await book([], [rule('A1:A10', ['Form!$N$1:$N$9'])]);
    const form = wb.sheet('Form')!;
    form.addTable({
      name: 'T',
      ref: 'N1:N4',
      columns: [{ name: 'a', totalsFunction: 'sum' }],
      totalsRow: true,
    });
    expect(() => form.resizeTable('T', 'N1:N6')).toThrow(
      /a data validation over A1:A10 reads the cells it would move/,
    );
  });
});
