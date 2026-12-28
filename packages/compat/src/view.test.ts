import type { SheetView, WorkbookView } from '@xcelljs/core';

import { describe, expect, it } from 'vitest';

import {
  fromCoreBookView,
  fromCoreView,
  toCoreBookView,
  toCoreView,
} from './view';

/** A view as the core reads a plain one. */
function core(over: Partial<SheetView> = {}): SheetView {
  return {
    workbookView: 0,
    selected: false,
    rightToLeft: false,
    showGridLines: true,
    showHeadings: true,
    showRuler: true,
    zoom: 100,
    normalZoom: 100,
    layout: 'normal',
    topLeftCell: undefined,
    pane: undefined,
    activeCell: undefined,
    ...over,
  };
}

describe('a view read as ExcelJS reads one', () => {
  it('gives the defaults ExcelJS gives, and only what is there', () => {
    expect(fromCoreView(core())).toEqual({
      workbookViewId: 0,
      rightToLeft: false,
      state: 'normal',
      showRuler: true,
      showRowColHeaders: true,
      showGridLines: true,
      zoomScale: 100,
      zoomScaleNormal: 100,
    });
  });

  it('writes a split flat on the view, as ExcelJS does', () => {
    expect(
      fromCoreView(
        core({
          pane: {
            frozen: true,
            x: 1,
            y: 2,
            topLeftCell: 'B3',
            active: 'bottomRight',
          },
          activeCell: 'A1',
        }),
      ),
    ).toMatchObject({
      state: 'frozen',
      xSplit: 1,
      ySplit: 2,
      topLeftCell: 'B3',
      activeCell: 'A1',
    });
    // A plain split says which pane is being worked in; a frozen one
    // does not — ExcelJS works it out from the splits (4.4.0).
    const split = fromCoreView(
      core({
        pane: {
          frozen: false,
          x: 2000,
          y: 0,
          topLeftCell: undefined,
          active: 'topRight',
        },
      }),
    );
    expect(split).toMatchObject({ state: 'split', activePane: 'topRight' });
    expect('topLeftCell' in split).toBe(false);
    expect(
      'activePane' in
        fromCoreView(
          core({
            pane: {
              frozen: true,
              x: 0,
              y: 1,
              topLeftCell: 'A2',
              active: 'bottomLeft',
            },
          }),
        ),
    ).toBe(false);
  });

  it('gives the cell a view with no split is scrolled to', () => {
    // ExcelJS drops this one; compat keeps what the file says.
    expect(fromCoreView(core({ topLeftCell: 'C3' }))).toMatchObject({
      state: 'normal',
      topLeftCell: 'C3',
    });
    expect(fromCoreView(core({ layout: 'pageLayout' }))).toMatchObject({
      style: 'pageLayout',
    });
  });
});

describe('a view written as ExcelJS writes one', () => {
  it('names the first unfrozen cell and the pane being worked in', () => {
    expect(toCoreView({ state: 'frozen', xSplit: 2, ySplit: 3 }, 0)).toEqual({
      pane: {
        frozen: true,
        x: 2,
        y: 3,
        topLeftCell: 'C4',
        active: 'bottomRight',
      },
    });
    // ExcelJS's own rule: rows alone leave the bottom left active, and
    // so does a freeze with nothing frozen at all (4.4.0, 2026-11-30).
    expect(toCoreView({ state: 'frozen', ySplit: 1 }, 0)).toMatchObject({
      pane: { active: 'bottomLeft', topLeftCell: 'A2' },
    });
    expect(toCoreView({ state: 'frozen', xSplit: 1 }, 0)).toMatchObject({
      pane: { active: 'topRight', topLeftCell: 'B1' },
    });
    expect(toCoreView({ state: 'frozen' }, 0)).toMatchObject({
      pane: { active: 'bottomLeft', topLeftCell: 'A1' },
    });
  });

  it('takes a split with the corner it names, and nothing else', () => {
    expect(
      toCoreView(
        { state: 'split', xSplit: 2000, ySplit: 3000, topLeftCell: 'G10' },
        0,
      ),
    ).toEqual({
      pane: {
        frozen: false,
        x: 2000,
        y: 3000,
        topLeftCell: 'G10',
        active: 'topLeft',
      },
    });
    expect(
      toCoreView({ state: 'split', activePane: 'bottomRight' }, 0),
    ).toEqual({ pane: { frozen: false, x: 0, y: 0, active: 'bottomRight' } });
  });

  it('carries everything a view says, and nothing it does not', () => {
    expect(
      toCoreView(
        {
          workbookViewId: 1,
          tabSelected: true,
          rightToLeft: true,
          showGridLines: false,
          showRowColHeaders: false,
          showRuler: false,
          zoomScale: 150,
          zoomScaleNormal: 80,
          style: 'pageLayout',
          activeCell: 'B2',
          topLeftCell: 'C3',
        },
        0,
      ),
    ).toEqual({
      workbookView: 1,
      selected: true,
      rightToLeft: true,
      showGridLines: false,
      showHeadings: false,
      showRuler: false,
      zoom: 150,
      normalZoom: 80,
      layout: 'pageLayout',
      activeCell: 'B2',
      topLeftCell: 'C3',
    });
    expect(toCoreView({}, 0)).toEqual({});
  });

  it('says what it cannot carry', () => {
    expect(() => toCoreView({ sheetId: 1 } as never, 2)).toThrow(/`sheetId`/);
    expect(() => toCoreView(null as never, 1)).toThrow(
      /a worksheet view must be an object: view 1/,
    );
  });
});

/** A window as the core reads one saying nothing. */
function window(over: Partial<WorkbookView> = {}): WorkbookView {
  return {
    x: undefined,
    y: undefined,
    width: undefined,
    height: undefined,
    firstSheet: undefined,
    activeTab: undefined,
    tabRatio: undefined,
    visibility: undefined,
    minimized: undefined,
    showHorizontalScroll: undefined,
    showVerticalScroll: undefined,
    showSheetTabs: undefined,
    autoFilterDateGrouping: undefined,
    ...over,
  };
}

describe('a workbook’s windows', () => {
  it('fills in what ExcelJS reads for a window that says nothing', () => {
    expect(fromCoreBookView(window())).toEqual({
      x: 0,
      y: 0,
      width: 25000,
      height: 10000,
      visibility: 'visible',
    });
    expect(
      fromCoreBookView(
        window({
          x: 240,
          y: 15,
          width: 16095,
          height: 9660,
          activeTab: 1,
          firstSheet: 2,
          visibility: 'hidden',
          tabRatio: 750,
        }),
      ),
    ).toEqual({
      x: 240,
      y: 15,
      width: 16095,
      height: 9660,
      activeTab: 1,
      firstSheet: 2,
      visibility: 'hidden',
    });
  });

  it('writes ExcelJS’s own fallbacks and keeps what ExcelJS cannot say', () => {
    expect(toCoreBookView({}, 0)).toEqual({
      x: 0,
      y: 0,
      width: 12000,
      height: 24000,
    });
    // `0` is nothing to ExcelJS as much as nothing is.
    expect(toCoreBookView({ width: 0, x: 5 }, 0)).toEqual({
      x: 5,
      y: 0,
      width: 12000,
      height: 24000,
    });
    expect(
      toCoreBookView(
        { visibility: 'visible', activeTab: 1, firstSheet: 0 },
        0,
        window({ tabRatio: 750, showSheetTabs: false, activeTab: 9 }),
      ),
    ).toEqual({
      x: 0,
      y: 0,
      width: 12000,
      height: 24000,
      activeTab: 1,
      firstSheet: 0,
      tabRatio: 750,
      showSheetTabs: false,
    });
    expect(toCoreBookView({ visibility: 'veryHidden' }, 0).visibility).toBe(
      'veryHidden',
    );
  });

  it('refuses a window that is not one, or says what ExcelJS cannot', () => {
    expect(() => toCoreBookView(null as never, 2)).toThrow(
      /a workbook view must be an object: view 2/,
    );
    expect(() => toCoreBookView({ tabRatio: 750 } as never, 0)).toThrow(
      /does not support `tabRatio` on a workbook view yet/,
    );
  });
});
