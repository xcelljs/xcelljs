import type { Freeze } from './sheet-views';

import { describe, expect, it } from 'vitest';

import { NS_MAIN, NS_MAIN_STRICT, Spelling } from './namespace';
import {
  frozenOf,
  frozenViews,
  readSheetViews,
  unpickedViews,
  writeSheetViews,
} from './sheet-views';

const ns = Spelling.DEFAULT;
const read = (markup: string | undefined) => readSheetViews(markup, ns);
const write = (
  markup: string | undefined,
  views: Parameters<typeof writeSheetViews>[2],
) => writeSheetViews(markup, ns, views);

describe('unpickedViews', () => {
  it('takes the tab out of the picked ones, in every view, and nothing else', () => {
    expect(
      unpickedViews(
        '<sheetViews><sheetView tabSelected="1" zoomScale="80" workbookViewId="0"><pane ySplit="1" state="frozen"/></sheetView>' +
          '<sheetView tabSelected="true" workbookViewId="1"/><extLst/></sheetViews>',
        ns,
      ),
    ).toBe(
      '<sheetViews><sheetView zoomScale="80" workbookViewId="0"><pane ySplit="1" state="frozen"/></sheetView>' +
        '<sheetView workbookViewId="1"/><extLst/></sheetViews>',
    );
  });

  it('has nothing to do where no tab is picked', () => {
    expect(unpickedViews(undefined, ns)).toBeUndefined();
    expect(
      unpickedViews(
        '<sheetViews><sheetView tabSelected="0" workbookViewId="0"/><sheetView workbookViewId="1"/></sheetViews>',
        ns,
      ),
    ).toBeUndefined();
  });
});

const PLAIN = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
const x = new Spelling('x', false, 'r');

/** What a sheet's views say once it is frozen that way, or unfrozen. */
const froze = (
  markup: string | undefined,
  freeze?: Freeze,
  spelling: Spelling = ns,
) => {
  const views = frozenViews(readSheetViews(markup, spelling), freeze);
  return views === undefined
    ? (markup ?? '')
    : writeSheetViews(markup, spelling, views);
};
const frozen = (markup: string | undefined, spelling: Spelling = ns) =>
  frozenOf(readSheetViews(markup, spelling));

describe('sheet views', () => {
  it('reads what a view says, and its defaults where it says nothing', () => {
    expect(read(undefined)).toEqual([]);
    // A view naming no window is the first one's.
    expect(read('<sheetViews><sheetView/></sheetViews>')[0]).toMatchObject({
      workbookView: 0,
      zoom: 100,
    });
    expect(read(PLAIN)).toEqual([
      {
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
      },
    ]);
    const said = read(
      '<sheetViews><sheetView workbookViewId="1" tabSelected="1" rightToLeft="1"' +
        ' showRuler="0" showRowColHeaders="0" showGridLines="0" zoomScale="150"' +
        ' zoomScaleNormal="80" view="pageLayout" topLeftCell="C3">' +
        '<selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>',
    );
    expect(said).toEqual([
      {
        workbookView: 1,
        selected: true,
        rightToLeft: true,
        showGridLines: false,
        showHeadings: false,
        showRuler: false,
        zoom: 150,
        normalZoom: 80,
        layout: 'pageLayout',
        topLeftCell: 'C3',
        pane: undefined,
        activeCell: 'B2',
      },
    ]);
  });

  it('reads a pane, and the cell of the pane being worked in', () => {
    const frozen = read(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="topRight" activeCell="B1" sqref="B1"/>' +
        '<selection pane="bottomRight" activeCell="B3" sqref="B3"/>' +
        '</sheetView></sheetViews>',
    );
    expect(frozen[0]!.pane).toEqual({
      frozen: true,
      x: 1,
      y: 2,
      topLeftCell: 'B3',
      active: 'bottomRight',
    });
    // The active pane's selection, not the first one written.
    expect(frozen[0]!.activeCell).toBe('B3');
    // A pane with no `state` is a plain split, and its numbers are
    // twentieths of a point rather than rows and columns (CT_Pane).
    const split = read(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="2000" ySplit="3000" topLeftCell="G10"/>' +
        '<selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
    );
    expect(split[0]!.pane).toEqual({
      frozen: false,
      x: 2000,
      y: 3000,
      topLeftCell: 'G10',
      active: 'topLeft',
    });
    expect(split[0]!.activeCell).toBe('A1');
    // `frozenSplit` is frozen too, and a corner the file does not name
    // (or names wrongly) is the top left.
    const odd = read(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="1" activePane="middle" state="frozenSplit"/>' +
        '</sheetView></sheetViews>',
    );
    expect(odd[0]!.pane).toMatchObject({ frozen: true, active: 'topLeft' });
  });

  it('writes a view where the sheet has none, and none at all', () => {
    expect(write(undefined, [])).toBe('');
    expect(write(undefined, [{}])).toBe(PLAIN);
    expect(write(undefined, [{ activeCell: 'B2' }])).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>',
    );
    expect(
      write(undefined, [
        {
          pane: {
            frozen: true,
            x: 1,
            y: 1,
            topLeftCell: 'B2',
            active: 'bottomRight',
          },
          activeCell: 'A1',
        },
      ]),
    ).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="bottomRight" activeCell="A1" sqref="A1"/>' +
        '</sheetView></sheetViews>',
    );
    // A new view's pane with no corner named is worked in at its top left.
    expect(write(undefined, [{ pane: { frozen: true, y: 1 } }])).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="1" state="frozen"/><selection/></sheetView></sheetViews>',
    );
    expect(
      write(undefined, [
        {
          selected: true,
          rightToLeft: true,
          showRuler: false,
          showHeadings: false,
          showGridLines: false,
          normalZoom: 80,
          layout: 'pageBreakPreview',
          topLeftCell: 'C3',
        },
      ]),
    ).toBe(
      '<sheetViews><sheetView workbookViewId="0" tabSelected="1"' +
        ' rightToLeft="1" showRuler="0" showRowColHeaders="0"' +
        ' showGridLines="0" zoomScaleNormal="80" view="pageBreakPreview"' +
        ' topLeftCell="C3"/></sheetViews>',
    );
    // The last view goes, and with it the whole element.
    expect(write(PLAIN, [])).toBe('');
  });

  it('leaves everything it does not model where it was', () => {
    const held =
      '<sheetViews><sheetView workbookViewId="0" windowProtection="1" zoomScalePageLayoutView="40">' +
      '<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozenSplit"/>' +
      '<selection pane="topRight" activeCell="B1" sqref="B1"/>' +
      '<pivotSelection pane="topRight"/>' +
      '<extLst><ext uri="{x}"/></extLst></sheetView></sheetViews>';
    const out = write(held, [
      { zoom: 150, pane: { frozen: true, x: 1, active: 'topRight' } },
    ]);
    // Its own attributes and the parts xcelljs does not model stay, and
    // a pane the file calls `frozenSplit` keeps that word.
    expect(out).toContain('windowProtection="1"');
    expect(out).toContain('zoomScalePageLayoutView="40"');
    expect(out).toContain('<pivotSelection pane="topRight"/>');
    expect(out).toContain('<extLst><ext uri="{x}"/></extLst>');
    expect(out).toContain('state="frozenSplit"');
    expect(out).toContain('zoomScale="150"');
    // Nothing of a view that says the same thing changes.
    expect(write(PLAIN, [{}])).toBe(PLAIN);
    expect(write(PLAIN, [{ zoom: 100, showGridLines: true }])).toBe(PLAIN);
  });

  it('adds the views past the end and drops the ones after the last', () => {
    const two = write(PLAIN, [{}, { workbookView: 1, zoom: 50 }]);
    expect(two).toBe(
      '<sheetViews><sheetView workbookViewId="0"/>' +
        '<sheetView workbookViewId="1" zoomScale="50"/></sheetViews>',
    );
    expect(read(two)).toHaveLength(2);
    expect(write(two, [{}])).toBe(PLAIN);
  });

  it('takes a pane off, and puts the cell on the one selection left', () => {
    const frozen = write(PLAIN, [
      { pane: { frozen: true, y: 1, active: 'bottomLeft' }, activeCell: 'A2' },
    ]);
    expect(frozen).toContain('state="frozen"');
    const plain = write(frozen, [{ activeCell: 'C3' }]);
    expect(plain).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<selection activeCell="C3" sqref="C3"/></sheetView></sheetViews>',
    );
    // With no cell to name, a selection saying nothing else goes.
    expect(write(plain, [{}])).toBe(PLAIN);
    // A view already naming a cell is told to name another one. The
    // ranges it had go with the cell, and so does the number of the one
    // being worked in — it would point past the single range left.
    expect(
      write(
        '<sheetViews><sheetView workbookViewId="0">' +
          '<selection activeCellId="1" activeCell="C3" sqref="C3 D4"/>' +
          '</sheetView></sheetViews>',
        [{ activeCell: 'D4' }],
      ),
    ).toContain('<selection activeCell="D4" sqref="D4"/>');
    // With nothing left to say, the selection itself goes.
    expect(
      write(
        '<sheetViews><sheetView workbookViewId="0">' +
          '<selection activeCellId="2" activeCell="C3" sqref="C3 D4"/>' +
          '</sheetView></sheetViews>',
        [{}],
      ),
    ).toBe(PLAIN);
    // A selection of the same cell keeps the ranges picked in it.
    const same =
      '<sheetViews><sheetView workbookViewId="0">' +
      '<selection activeCellId="1" activeCell="D4" sqref="C3 D4"/>' +
      '</sheetView></sheetViews>';
    expect(write(same, [{ activeCell: 'D4' }])).toBe(same);
  });

  it('keeps the selections of the panes it is not told about', () => {
    const held =
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
      '<pane xSplit="2000" ySplit="3000" topLeftCell="E13" activePane="bottomRight"/>' +
      '<selection sqref="A1:B2"/>' +
      '<selection pane="topRight" activeCell="G1" sqref="G1"/>' +
      '<selection pane="bottomLeft" activeCell="A20" sqref="A20"/>' +
      '<selection pane="bottomRight" activeCell="E13" sqref="C4:D5 E13:F14"/>' +
      '</sheetView></sheetViews>';
    // Each pane is worked in on its own, and only the cell of the one
    // being worked in is xcelljs's to say — the ranges picked in them
    // all stay, the active pane's included.
    const out = write(held, [
      {
        selected: true,
        zoom: 80,
        pane: {
          x: 2000,
          y: 3000,
          topLeftCell: 'E13',
          active: 'bottomRight',
        },
        activeCell: 'E13',
      },
    ]);
    expect(out).toBe(
      held.replace('workbookViewId="0"', 'workbookViewId="0" zoomScale="80"'),
    );
    // The panes a smaller split no longer has take their selections.
    const rows = write(held, [
      { selected: true, pane: { y: 3000, active: 'bottomLeft' } },
    ]);
    expect(rows).toContain('<selection sqref="A1:B2"/>');
    // The pane being worked in is told which cell that is, and this one
    // is told of none.
    expect(rows).toContain('<selection pane="bottomLeft"/>');
    expect(rows).not.toContain('topRight');
    expect(rows).not.toContain('bottomRight');
  });

  it('puts a new view where the schema has it, and keeps the rest', () => {
    const held =
      '<sheetViews><sheetView workbookViewId="0"/>' +
      '<extLst><ext uri="{a}"/></extLst></sheetViews>';
    // CT_SheetViews has the views before the extension list.
    expect(write(held, [{}, { workbookView: 1, zoom: 50 }])).toBe(
      '<sheetViews><sheetView workbookViewId="0"/>' +
        '<sheetView workbookViewId="1" zoomScale="50"/>' +
        '<extLst><ext uri="{a}"/></extLst></sheetViews>',
    );
    // With no view left there is no element either, and what it holds
    // would go with it, so that is refused instead.
    expect(() => write(held, [])).toThrow(/does not model/);
  });

  it('writes a split pane and the selection of the pane being worked in', () => {
    expect(
      write(PLAIN, [
        {
          pane: { x: 2000, y: 3000, topLeftCell: 'G10', active: 'bottomRight' },
          activeCell: 'A1',
        },
      ]),
    ).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="2000" ySplit="3000" topLeftCell="G10" activePane="bottomRight"/>' +
        '<selection pane="bottomRight" activeCell="A1" sqref="A1"/>' +
        '</sheetView></sheetViews>',
    );
    // A pane the view did not have goes in before everything else.
    const added = write(
      '<sheetViews><sheetView workbookViewId="0"><extLst><ext uri="{x}"/></extLst></sheetView></sheetViews>',
      [{ pane: { frozen: true, y: 1 } }],
    );
    expect(added).toContain(
      '<sheetView workbookViewId="0"><pane ySplit="1" state="frozen"/><selection/>',
    );
  });
});

describe('frozen panes', () => {
  it('reads what the first view holds in place, and only that', () => {
    expect(frozen(undefined)).toBeUndefined();
    expect(frozen('<sheetViews/>')).toBeUndefined();
    expect(frozen(PLAIN)).toBeUndefined();
    // A split that is not frozen holds nothing in place.
    expect(
      frozen(
        '<sheetViews><sheetView><pane xSplit="900"/></sheetView></sheetViews>',
      ),
    ).toBeUndefined();
    expect(
      frozen(
        '<x:sheetViews><x:sheetView><x:pane ySplit="2" state="frozen"/></x:sheetView></x:sheetViews>',
        x,
      ),
    ).toEqual({ rows: 2, columns: 0 });
    expect(
      frozen(
        '<sheetViews><sheetView><pane xSplit="1" ySplit="3" state="frozenSplit"/></sheetView></sheetViews>',
      ),
    ).toEqual({ rows: 3, columns: 1 });
  });

  it('writes the pane and the cell left to work in', () => {
    expect(froze(undefined, { rows: 1, columns: 0 })).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>' +
        '</sheetView></sheetViews>',
    );
    expect(froze(undefined, { rows: 0, columns: 2 }, x)).toBe(
      '<x:sheetViews><x:sheetView workbookViewId="0">' +
        '<x:pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/>' +
        '<x:selection pane="topRight" activeCell="C1" sqref="C1"/>' +
        '</x:sheetView></x:sheetViews>',
    );
    expect(froze(undefined, { rows: 2, columns: 1 })).toContain(
      '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="bottomRight" activeCell="B3" sqref="B3"/>',
    );
    // Nothing frozen leaves no views at all.
    expect(froze(undefined)).toBe('');
    expect(froze(undefined, { rows: 0, columns: 0 })).toBe('');
  });

  it('freezes the first view and leaves the others where they are', () => {
    const markup =
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="5" state="frozen"/>' +
      '<selection activeCell="C3" sqref="C3"/><extLst/></sheetView>' +
      '<sheetView workbookViewId="1"><pane xSplit="9"/></sheetView></sheetViews>';
    // The top-left pane is still there, so its selection stays; the new
    // bottom-left one is told the cell left to work in.
    // The pane the view already had is edited where it stands, so what
    // it says that xcelljs does not stays where it was written.
    const rows = froze(markup, { rows: 1, columns: 0 });
    expect(rows).toBe(
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
        '<pane state="frozen" ySplit="1" topLeftCell="A2" activePane="bottomLeft"/>' +
        '<selection activeCell="C3" sqref="C3"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/><extLst/></sheetView>' +
        '<sheetView workbookViewId="1"><pane xSplit="9"/></sheetView></sheetViews>',
    );
    // Unfreezing takes the pane and the selections of the panes it made;
    // the cell being worked in stays the cell being worked in.
    expect(froze(rows)).toBe(
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
        '<selection activeCell="A2" sqref="A2"/><extLst/></sheetView>' +
        '<sheetView workbookViewId="1"><pane xSplit="9"/></sheetView></sheetViews>',
    );
    // A split that is not frozen is not xcelljs's to unfreeze.
    const split =
      '<sheetViews><sheetView><pane xSplit="900" activePane="topRight"/><selection pane="topRight"/></sheetView></sheetViews>';
    expect(froze(split)).toBe(split);
    expect(froze('<sheetViews></sheetViews>')).toBe(
      '<sheetViews></sheetViews>',
    );
  });

  it('judges elements by namespace, not by prefix', () => {
    // A frozen pane of another namespace is neither read nor removed.
    const foreign =
      '<sheetViews xmlns:z="urn:z"><sheetView><z:pane ySplit="1" state="frozen"/></sheetView></sheetViews>';
    expect(frozen(foreign)).toBeUndefined();
    expect(froze(foreign)).toBe(foreign);
    expect(froze(foreign, { rows: 2, columns: 0 })).toContain(
      '<z:pane ySplit="1" state="frozen"/>',
    );
    // SpreadsheetML under a prefix declared inside the element is found.
    expect(
      frozen(
        `<sheetViews><s:sheetView xmlns:s="${NS_MAIN}"><s:pane ySplit="4" state="frozen"/></s:sheetView></sheetViews>`,
      ),
    ).toEqual({ rows: 4, columns: 0 });
    // A default namespace redeclared to something else hides SpreadsheetML.
    expect(
      frozen(
        '<sheetViews><sheetView xmlns="urn:other"><pane ySplit="4" state="frozen"/></sheetView></sheetViews>',
      ),
    ).toBeUndefined();
    // And an alias the part root declares is the same namespace.
    const root = Spelling.fromRoot('worksheet', [
      { name: 'xmlns', value: NS_MAIN },
      { name: 'xmlns:s', value: NS_MAIN },
    ]);
    expect(
      frozen(
        '<sheetViews><sheetView><s:pane ySplit="3" state="frozen"/></sheetView></sheetViews>',
        root,
      ),
    ).toEqual({ rows: 3, columns: 0 });
  });

  it('writes panes under a redeclared default namespace', () => {
    const hiding = 'xmlns="urn:other"';
    const markup = `<sheetViews xmlns:s="${NS_MAIN}"><s:sheetView ${hiding} workbookViewId="0"/></sheetViews>`;
    const held = froze(markup, { rows: 1, columns: 0 });
    expect(held).toBe(
      `<sheetViews xmlns:s="${NS_MAIN}"><s:sheetView ${hiding} workbookViewId="0">` +
        '<s:pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<s:selection pane="bottomLeft" activeCell="A2" sqref="A2"/>' +
        '</s:sheetView></sheetViews>',
    );
    expect(frozen(held)).toEqual({ rows: 1, columns: 0 });
    expect(frozen(froze(held))).toBeUndefined();
    // A view added to an empty <sheetViews> uses the bindings in it.
    const added = froze(`<sheetViews ${hiding}/>`, { rows: 0, columns: 2 });
    expect(added).toContain(
      `<sheetView xmlns="${NS_MAIN}" workbookViewId="0"><pane xSplit="2"`,
    );
    expect(frozen(added)).toEqual({ rows: 0, columns: 2 });
    expect(froze('<sheetViews/>', { rows: 0, columns: 0 })).toBe(
      '<sheetViews/>',
    );
    // A Strict part's spelling is not written into a Transitional one.
    const strict = froze(
      `<sheetViews xmlns:s="${NS_MAIN}"><s:sheetView xmlns="${NS_MAIN_STRICT}"/></sheetViews>`,
      { rows: 2, columns: 0 },
    );
    expect(strict).toContain('<s:pane ySplit="2"');
    expect(strict).not.toContain('<pane');
  });
});
