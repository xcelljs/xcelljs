import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

function book(...names: string[]): Workbook {
  const wb = new Workbook();
  for (const name of names) wb.addWorksheet(name).getCell('A1').value = name;
  return wb;
}

async function reread(wb: Workbook): Promise<Workbook> {
  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  return back;
}

const names = (wb: Workbook) => wb.worksheets.map((ws) => ws.name);

describe('ws.orderNo', () => {
  // What ExcelJS 4.4.0 answers to the same calls (2027-01-02).
  it('counts as ExcelJS counts, and orders the sheets', async () => {
    const wb = book('a', 'b', 'c');
    expect(wb.worksheets.map((ws) => ws.orderNo)).toEqual([1, 2, 3]);
    wb.getWorksheet('c')!.orderNo = 0;
    expect(names(wb)).toEqual(['c', 'a', 'b']);
    // Two of one number stand as they were added.
    wb.getWorksheet('b')!.orderNo = 1;
    expect(names(wb)).toEqual(['c', 'a', 'b']);
    wb.getWorksheet('a')!.orderNo = 1.5;
    expect(names(wb)).toEqual(['c', 'b', 'a']);

    const back = await reread(wb);
    expect(names(back)).toEqual(['c', 'b', 'a']);
    expect(back.worksheets.map((ws) => ws.orderNo)).toEqual([0, 1, 2]);
    const seen: string[] = [];
    back.addWorksheet('d').orderNo = -1;
    back.eachSheet((ws) => seen.push(ws.name));
    expect(seen).toEqual(['d', 'c', 'b', 'a']);
    back.removeWorksheet('a');
    expect(back.addWorksheet('e').orderNo).toBe(2);
    expect(names(await reread(back))).toEqual(['d', 'c', 'b', 'e']);
  });

  it('swaps two sheets, and orders them all in one loop', () => {
    const wb = book('a', 'b', 'c');
    const [a, , c] = wb.worksheets as [never, never, never] as unknown as [
      { orderNo: number },
      unknown,
      { orderNo: number },
    ];
    [a.orderNo, c.orderNo] = [c.orderNo, a.orderNo];
    expect(names(wb)).toEqual(['c', 'b', 'a']);
    for (const [at, name] of ['b', 'a', 'c'].entries())
      wb.getWorksheet(name)!.orderNo = at;
    expect(names(wb)).toEqual(['b', 'a', 'c']);
  });

  it('opens on the place `wb.views` names, or on the sheet the file picked', async () => {
    const wb = book('a', 'b');
    wb.views = [{ activeTab: 0 }];
    wb.getWorksheet('b')!.orderNo = 0;
    expect(wb.views[0]!.activeTab).toBe(0);
    // The sheet the file has picked says so itself. ExcelJS leaves the
    // window on the other, and Excel then opens the two picked together.
    const picked = book('a', 'b');
    picked.views = [{ activeTab: 0 }];
    picked.getWorksheet('a')!.core.views = [{ selected: true }];
    const back = await reread(picked);
    back.getWorksheet('b')!.orderNo = -1;
    expect(names(back)).toEqual(['b', 'a']);
    expect(back.views![0]!.activeTab).toBe(1);
  });

  it('takes a number, and says nothing of a sheet that is gone', () => {
    const wb = book('a', 'b');
    for (const to of ['1', Number.NaN, undefined])
      expect(() => {
        wb.getWorksheet('a')!.orderNo = to as number;
      }).toThrow(/`orderNo` must be a number/);
    const gone = wb.getWorksheet('a')!;
    wb.removeWorksheet('a');
    gone.orderNo = 5;
    expect(names(wb)).toEqual(['b']);
  });

  it('numbers a sheet added through the core', () => {
    const wb = book('a');
    wb.xcelljs.addSheet('b');
    expect(wb.worksheets.map((ws) => ws.orderNo)).toEqual([1, 2]);
  });
});
