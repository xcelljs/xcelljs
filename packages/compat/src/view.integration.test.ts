/**
 * Worksheet views through the compat surface, against the markup
 * ExcelJS 4.4.0 wrote for the same code (measured 2026-11-30).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

/** What a written sheet says about its views. */
async function viewsOf(wb: Workbook): Promise<string> {
  const written = partOf(
    new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    'xl/worksheets/sheet1.xml',
  )!;
  return (
    /<sheetViews>.*?<\/sheetViews>|<sheetViews\/>/s.exec(written)?.[0] ?? ''
  );
}

function sheet(): Workbook {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  return wb;
}

describe('worksheet views', () => {
  it('writes the README’s frozen view as ExcelJS writes it', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.views = [
      {
        state: 'frozen',
        xSplit: 1,
        ySplit: 1,
        topLeftCell: 'G10',
        activeCell: 'A1',
      },
    ];
    expect(await viewsOf(wb)).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="1" ySplit="1" topLeftCell="G10" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="bottomRight" activeCell="A1" sqref="A1"/>' +
        '</sheetView></sheetViews>',
    );
  });

  it('writes the README’s split view as ExcelJS writes it', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.views = [
      {
        state: 'split',
        xSplit: 2000,
        ySplit: 3000,
        topLeftCell: 'G10',
        activeCell: 'A1',
      },
    ];
    // A split pane carries no `state`, and the selection of the top-left
    // pane carries no `pane` (4.4.0). The splits are twentieths of a
    // point, whatever the README calls them.
    expect(await viewsOf(wb)).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="2000" ySplit="3000" topLeftCell="G10"/>' +
        '<selection activeCell="A1" sqref="A1"/>' +
        '</sheetView></sheetViews>',
    );
  });

  it('writes what is drawn, and leaves the defaults unwritten', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.views = [
      { style: 'pageLayout', zoomScale: 150, showGridLines: false },
    ];
    expect(await viewsOf(wb)).toBe(
      '<sheetViews><sheetView workbookViewId="0" showGridLines="0"' +
        ' zoomScale="150" view="pageLayout"/></sheetViews>',
    );
    const other = sheet();
    other.getWorksheet('S')!.views = [
      {
        rightToLeft: true,
        showRuler: false,
        showRowColHeaders: false,
        zoomScaleNormal: 80,
      },
    ];
    expect(await viewsOf(other)).toBe(
      '<sheetViews><sheetView workbookViewId="0" rightToLeft="1" showRuler="0"' +
        ' showRowColHeaders="0" zoomScaleNormal="80"/></sheetViews>',
    );
    // Everything at its default leaves the view as a new sheet has it.
    const plain = sheet();
    plain.getWorksheet('S')!.views = [
      {
        state: 'normal',
        zoomScale: 100,
        showGridLines: true,
        rightToLeft: false,
      },
    ];
    expect(await viewsOf(plain)).toBe(
      '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
    );
  });

  it('reads back what it wrote, as ExcelJS reads it', async () => {
    const wb = sheet();
    wb.getWorksheet('S')!.views = [
      { state: 'frozen', ySplit: 3, zoomScale: 150 },
    ];
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.views).toEqual([
      {
        workbookViewId: 0,
        rightToLeft: false,
        state: 'frozen',
        xSplit: 0,
        ySplit: 3,
        topLeftCell: 'A4',
        showRuler: true,
        showRowColHeaders: true,
        showGridLines: true,
        zoomScale: 150,
        zoomScaleNormal: 100,
      },
    ]);
    const split = sheet();
    split.getWorksheet('S')!.views = [
      { state: 'split', xSplit: 1000, activePane: 'topRight' },
    ];
    const read = new Workbook();
    await read.xlsx.load(await split.xlsx.writeBuffer());
    expect(read.getWorksheet('S')!.views[0]).toMatchObject({
      state: 'split',
      xSplit: 1000,
      ySplit: 0,
      activePane: 'topRight',
    });
  });

  it('keeps the cell a view with no split is scrolled to', async () => {
    // ExcelJS writes the active cell only where `state` is the word
    // `normal`, and drops `topLeftCell` there altogether (4.4.0);
    // compat writes both, which Excel reads back.
    const wb = sheet();
    wb.getWorksheet('S')!.views = [{ activeCell: 'B2', topLeftCell: 'C3' }];
    expect(await viewsOf(wb)).toBe(
      '<sheetViews><sheetView workbookViewId="0" topLeftCell="C3">' +
        '<selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>',
    );
  });

  it('is a copy, frozen all the way down', () => {
    const ws = sheet().getWorksheet('S')!;
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    const held = ws.views;
    expect(() => {
      (held[0] as { zoomScale: number }).zoomScale = 50;
    }).toThrow(TypeError);
    // The array as well: in ExcelJS `views.push(…)` is written, and here
    // it would only grow a copy nobody reads.
    expect(() => held.push({ zoomScale: 50 } as never)).toThrow(TypeError);
    expect(ws.views[0]!.zoomScale).toBe(100);
  });

  it('keeps what ExcelJS’s shape cannot say', async () => {
    const held =
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0" topLeftCell="B2">' +
      '<pane xSplit="2000" ySplit="3000" topLeftCell="E13" activePane="bottomRight"/>' +
      '<selection sqref="A1:B2"/>' +
      '<selection pane="topRight" activeCell="G1" sqref="G1"/>' +
      '<selection pane="bottomLeft" activeCell="A20" sqref="A20"/>' +
      '<selection pane="bottomRight" activeCell="E13" sqref="C4:D5 E13:F14"/>' +
      '</sheetView></sheetViews>';
    const made = new Uint8Array(
      (await sheet().xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const given = repack(made, {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(part)
            .replace(/<sheetViews>.*?<\/sheetViews>|<sheetViews\/>/s, held),
        ),
    });
    const wb = new Workbook();
    await wb.xlsx.load(given);
    const ws = wb.getWorksheet('S')!;
    // The tab being picked, the ranges picked in each pane and the cell
    // the view is scrolled to are all things ExcelJS's shape cannot say,
    // and it drops them; writing a zoom back keeps every one.
    ws.views = ws.views.map((view) => ({ ...view, zoomScale: 80 }));
    expect(await viewsOf(wb)).toBe(
      held.replace('topLeftCell="B2"', 'topLeftCell="B2" zoomScale="80"'),
    );
  });

  it('takes the views a sheet is added with', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    ws.getCell('A1').value = 1;
    expect(await viewsOf(wb)).toContain('state="frozen"');
    expect(ws.views[0]!.state).toBe('frozen');
  });

  it('says what it cannot take', () => {
    const ws = sheet().getWorksheet('S')!;
    expect(() => (ws.views = { state: 'frozen' } as never)).toThrow(
      /must be an array/,
    );
    expect(
      () => (ws.views = [{ state: 'frozen', firstRow: 2 } as never]),
    ).toThrow(/`firstRow`/);
    // The core's own checks still have their say.
    expect(() => (ws.views = [{ zoomScale: 1000 }])).toThrow(/zoom/);
    // A view is of one of the workbook's windows, and a new workbook
    // opens in one — so there is no second view to be had.
    expect(() => (ws.views = [{}, {}])).toThrow(
      /both of the workbook’s window/,
    );
    expect(() => (ws.views = [{ workbookViewId: 1 }])).toThrow(
      /opens in 1 window/,
    );
  });
});

/** What a written workbook says about its windows. */
async function bookViewsOf(wb: Workbook): Promise<string> {
  const written = partOf(
    new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    'xl/workbook.xml',
  )!;
  return /<bookViews>.*?<\/bookViews>/s.exec(written)?.[0] ?? '';
}

describe('workbook views', () => {
  it('writes the window ExcelJS writes for the same code', async () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    wb.addWorksheet('b');
    wb.views = [
      {
        x: 100,
        y: 200,
        width: 10000,
        height: 20000,
        firstSheet: 1,
        activeTab: 1,
        visibility: 'visible',
      },
    ];
    // ExcelJS 4.4.0 wrote exactly these attributes (measured 2026-12-01);
    // it says nothing of a visible window, and neither does compat.
    expect(await bookViewsOf(wb)).toBe(
      '<bookViews><workbookView xWindow="100" yWindow="200" ' +
        'windowWidth="10000" windowHeight="20000" firstSheet="1" activeTab="1"/></bookViews>',
    );
  });

  it('falls back where ExcelJS falls back, and reads back as ExcelJS reads', async () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    wb.addWorksheet('b');
    wb.views = [{ activeTab: 1 }];
    // ExcelJS writes 0, 0, 12000 and 24000 for a window that says
    // nothing of where it is (measured 4.4.0, 2026-12-01).
    expect(await bookViewsOf(wb)).toBe(
      '<bookViews><workbookView xWindow="0" yWindow="0" ' +
        'windowWidth="12000" windowHeight="24000" activeTab="1"/></bookViews>',
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    // And reading one fills in 25000 and 10000, not the ones it writes.
    expect(back.views).toEqual([
      {
        x: 0,
        y: 0,
        width: 12000,
        height: 24000,
        activeTab: 1,
        visibility: 'visible',
      },
    ]);
  });

  it('says nothing at all for a file naming no window', async () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    wb.views = [];
    const bytes = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    expect(partOf(bytes, 'xl/workbook.xml')).not.toContain('bookViews');
    const back = new Workbook();
    await back.xlsx.load(bytes);
    // ExcelJS gives `undefined` there, not an empty list (measured
    // 4.4.0, 2026-12-01).
    expect(back.views).toBeUndefined();
  });

  it('keeps what ExcelJS’s shape cannot say', async () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    // A file saying more than ExcelJS can: ExcelJS drops the tab bar's
    // width on the way out, and compat keeps it.
    const bytes = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/workbook.xml': (part) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(part)
              .replace('<workbookView ', '<workbookView tabRatio="750" '),
          ),
      },
    );
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.views).toEqual([
      expect.objectContaining({ x: 0, y: 0, visibility: 'visible' }),
    ]);
    back.views = [{ ...back.views![0], activeTab: 0 }];
    expect(await bookViewsOf(back)).toContain('tabRatio="750"');
  });
});
