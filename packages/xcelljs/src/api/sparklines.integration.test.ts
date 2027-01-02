import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { Workbook } from './workbook';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';

const line = (cell: string, f?: string) =>
  `<x14:sparkline>${f === undefined ? '' : `<xm:f>${f}</xm:f>`}<xm:sqref>${cell}</xm:sqref></x14:sparkline>`;

/** A sheet `Spark` of sparklines over the cells of `Data` and its own. */
async function book(): Promise<Workbook> {
  const wb = new Workbook();
  const data = wb.addSheet('Data');
  for (let r = 1; r <= 6; r++)
    for (let c = 1; c <= 5; c++) data.cell(r, c).value = r * c;
  wb.addSheet('Spark').cell('C4').value = 1;
  const pkg = await OpcPackage.open(await wb.write());
  const part = '/xl/worksheets/sheet2.xml';
  pkg.setPart(
    part,
    utf8Encode(
      utf8Decode(await pkg.read(part)).replace(
        '</worksheet>',
        `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}">` +
          `<x14:sparklineGroups xmlns:xm="${XM}">` +
          `<x14:sparklineGroup dateAxis="1"><x14:colorSeries rgb="FF376092"/><xm:f>Data!A6:E6</xm:f>` +
          `<x14:sparklines>${line('A1', 'Data!A1:E1')}${line('A2', 'Spark!C4:F4')}</x14:sparklines>` +
          '</x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>',
      ),
    ),
  );
  return Workbook.read(await pkg.write());
}

/** What each sparkline group of sheet `n` says, in file order. */
async function drawn(wb: Workbook, n = 2): Promise<string[]> {
  const pkg = await OpcPackage.open(await wb.write());
  const xml = utf8Decode(await pkg.read(`/xl/worksheets/sheet${n}.xml`));
  return [
    ...xml.matchAll(/<x14:sparklineGroup .*?<\/x14:sparklineGroup>/g),
  ].map(([group]) =>
    [...group.matchAll(/<xm:(?:f|sqref)>(.*?)<\/xm/g)]
      .map((m) => m[1])
      .join(' '),
  );
}

// What is expected is what Excel wrote for the same edit (16.115, 2027-01-02),
// but for what is said of it below.
describe('sparklines', () => {
  it('follow rows and columns of the sheet they read', async () => {
    const wb = await book();
    wb.sheet('Data')!.insertRows(1, 2);
    wb.sheet('Data')!.deleteColumns(2);
    expect(await drawn(wb)).toEqual([
      'Data!A8:D8 Data!A3:D3 A1 Spark!C4:F4 A2',
    ]);
  });

  it('follow rows of the sheet they are on, and go with them', async () => {
    const wb = await book();
    const spark = wb.sheet('Spark')!;
    spark.insertRows(2, 1);
    expect(await drawn(wb)).toEqual([
      'Data!A6:E6 Data!A1:E1 A1 Spark!C5:F5 A3',
    ]);
    spark.deleteRows(1, 1);
    expect(await drawn(wb)).toEqual(['Data!A6:E6 Spark!C4:F4 A2']);
    spark.deleteRows(2, 1);
    expect(await drawn(wb)).toEqual([]);
  });

  it('name a renamed sheet, and nothing of a removed one', async () => {
    const wb = await book();
    wb.sheet('Data')!.name = 'My Data';
    expect(await drawn(wb)).toEqual([
      "'My Data'!A6:E6 'My Data'!A1:E1 A1 Spark!C4:F4 A2",
    ]);
    wb.removeSheet('My Data');
    // Excel writes `#REF!` for the dates, and cannot open what it wrote.
    expect(await drawn(wb)).toEqual(['A1 Spark!C4:F4 A2']);
  });

  it('come along with a copy of their sheet, reading the copy', async () => {
    const wb = await book();
    wb.copySheet('Spark');
    expect(await drawn(wb, 3)).toEqual([
      "Data!A6:E6 Data!A1:E1 A1 'Spark (2)'!C4:F4 A2",
    ]);
    expect(await drawn(wb)).toEqual([
      'Data!A6:E6 Data!A1:E1 A1 Spark!C4:F4 A2',
    ]);
  });

  it('are copied with their rows, in a group of their own', async () => {
    const wb = await book();
    const spark = wb.sheet('Spark')!;
    spark.insertCopiedRows(5, 1, 1);
    expect(await drawn(wb)).toEqual([
      'Data!A6:E6 Data!A1:E1 A1 Spark!C4:F4 A2',
      'Data!A10:E10 Data!A5:E5 A5',
    ]);
    // Upwards, the copy would read above the first row.
    const up = await book();
    up.sheet('Spark')!.insertRows(1, 1);
    expect(() => up.sheet('Spark')!.insertCopiedRows(1, 2, 1)).toThrow(
      'the copy of a sparkline would read cells off the sheet (Data!A1:E1)',
    );
    expect(await drawn(up)).toEqual([
      'Data!A6:E6 Data!A1:E1 A2 Spark!C5:F5 A3',
    ]);
  });
});
