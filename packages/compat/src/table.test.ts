import type { TableEntry } from '@xcelljs/core';

import { describe, expect, it } from 'vitest';

import {
  corner,
  findTable,
  fromCoreTable,
  planTable,
  tableName,
} from './table';

const base = (over: Record<string, unknown> = {}) =>
  ({
    name: 'T',
    ref: 'A1',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [
      [1, 2],
      [3, 4],
    ],
    ...over,
  }) as never;

describe('the table compat gives the core', () => {
  it('works the range out of the top-left cell', () => {
    // ExcelJS takes only the top-left cell out of `ref` and works the rest
    // out from the columns and the rows: `ref: 'A1:B5'` on a table of two
    // rows came out as `A1:B3` (measured 4.4.0, 2026-11-27).
    expect(planTable(base()).input.ref).toBe('A1:B3');
    expect(planTable(base({ ref: 'A1:Z99' })).input.ref).toBe('A1:B3');
    expect(planTable(base({ ref: 'C2' })).input.ref).toBe('C2:D4');
    // A header row and a totals row are rows of the range too.
    expect(planTable(base({ headerRow: false })).input.ref).toBe('A1:B2');
    expect(planTable(base({ totalsRow: true })).input.ref).toBe('A1:B4');
  });

  it('fills the style in, as ExcelJS does before it writes', () => {
    // `validate` gives a table with no style `TableStyleMedium2` and every
    // flag off (4.4.0) — the core bands the rows by default, so all four
    // are spelled out.
    expect(planTable(base()).input.style).toEqual({
      name: 'TableStyleMedium2',
      firstColumn: false,
      lastColumn: false,
      rowStripes: false,
      columnStripes: false,
    });
    expect(
      planTable(
        base({ style: { theme: 'TableStyleDark3', showRowStripes: true } }),
      ).input.style,
    ).toMatchObject({ name: 'TableStyleDark3', rowStripes: true });
    // `null` is ExcelJS's own way of asking for no style at all.
    expect(
      planTable(base({ style: { theme: null } })).input.style,
    ).toMatchObject({ name: null });
  });

  it('turns the filter buttons on for the table when a column asks', () => {
    // The file keeps a button per column, but Excel's Table Design has one
    // switch for the table and so has the core (apps/docs/migration.md).
    expect(planTable(base()).input.autoFilter).toBe(false);
    expect(
      planTable(
        base({ columns: [{ name: 'a', filterButton: true }, { name: 'b' }] }),
      ).input.autoFilter,
    ).toBe(true);
  });

  it('labels the first totals cell `Total`, as ExcelJS does', () => {
    // `validate` assigns it unless the column names one (4.4.0). ExcelJS
    // writes the label on a table with no totals row too, where it says
    // nothing and the core turns it down.
    expect(planTable(base({ totalsRow: true })).input.columns).toEqual([
      { name: 'a', filterButton: false, totalsLabel: 'Total' },
      { name: 'b', filterButton: false },
    ]);
    expect(planTable(base()).input.columns).toEqual([
      { name: 'a', filterButton: false },
      { name: 'b', filterButton: false },
    ]);
    expect(
      planTable(
        base({
          totalsRow: true,
          columns: [
            { name: 'a', totalsRowLabel: 'Totals:' },
            { name: 'b', totalsRowFunction: 'sum' },
          ],
        }),
      ).input.columns,
    ).toEqual([
      { name: 'a', filterButton: false, totalsLabel: 'Totals:' },
      { name: 'b', filterButton: false, totalsFunction: 'sum' },
    ]);
  });

  it('leaves the first column the function it was given', () => {
    // ExcelJS labels it `Total` anyway and writes both into the file,
    // where the cell then says one thing and the column another
    // (`totalsRowLabel="Total" totalsRowFunction="stdDev"` with `A4` =
    // `"Total"`, measured 4.4.0, 2026-11-27). The core turns that down.
    expect(
      planTable(
        base({
          totalsRow: true,
          columns: [{ name: 'a', totalsRowFunction: 'stdDev' }, { name: 'b' }],
        }),
      ).input.columns![0]!,
    ).toEqual({ name: 'a', filterButton: false, totalsFunction: 'stdDev' });
    // A column that totals nothing is labelled as usual.
    expect(
      planTable(
        base({
          totalsRow: true,
          columns: [{ name: 'a', totalsRowFunction: 'none' }, { name: 'b' }],
        }),
      ).input.columns![0]!,
    ).toEqual({ name: 'a', filterButton: false, totalsLabel: 'Total' });
  });

  it('takes `none`, which is how ExcelJS says a column totals nothing', () => {
    expect(
      planTable(
        base({
          totalsRow: true,
          columns: [{ name: 'a' }, { name: 'b', totalsRowFunction: 'none' }],
        }),
      ).input.columns![1]!,
    ).toEqual({ name: 'b', filterButton: false });
  });

  it('takes a custom function and the formula it runs', () => {
    expect(
      planTable(
        base({
          totalsRow: true,
          columns: [
            { name: 'a' },
            {
              name: 'b',
              totalsRowFunction: 'custom',
              totalsRowFormula: 'ROW()',
            },
          ],
        }),
      ).input.columns![1]!,
    ).toEqual({
      name: 'b',
      filterButton: false,
      totalsFunction: 'custom',
      totalsFormula: 'ROW()',
    });
  });

  it('says where every cell goes before anything is written', () => {
    const plan = planTable(base({ totalsRow: true }));
    expect(plan.footprint).toHaveLength(8);
    // Where it lands, which the sheet checks against its other tables
    // before it writes a cell.
    expect(plan.range).toEqual({ top: 1, left: 1, bottom: 4, right: 2 });
    // The header row and the totals row are the core's to write.
    expect(plan.clear).toEqual([
      [1, 1],
      [1, 2],
      [4, 1],
      [4, 2],
    ]);
    expect(plan.data).toEqual([
      { row: 2, col: 1, value: 1 },
      { row: 2, col: 2, value: 2 },
      { row: 3, col: 1, value: 3 },
      { row: 3, col: 2, value: 4 },
    ]);
    // A short row leaves the cells past it as they were: ExcelJS walks
    // the values it was given and no further, so a `B2` that already held
    // something still held it (measured 4.4.0, 2026-11-27).
    expect(planTable(base({ rows: [[1]] })).data).toEqual([
      { row: 2, col: 1, value: 1 },
    ]);
    // A row with more values than the table is wide has nowhere to put
    // them, and ExcelJS breaks on it ("Cannot read properties of
    // undefined (reading 'style')").
    expect(() => planTable(base({ rows: [[1, 2, 3]] }))).toThrow(
      /row 0 of a table has 3 values, and the table has 2 columns/,
    );
    expect(() => planTable(base({ rows: ['no'] }))).toThrow(
      /row 0 of a table must be an array/,
    );
  });

  it('turns ExcelJS\u2019s two names round for the core', () => {
    // The core's `name` is the file's `displayName` — the name formulas
    // answer to — and its `nameAttribute` the file's `name`, which is the
    // one ExcelJS keys its tables on. A second name saying the same thing
    // asks for nothing, so only one goes down.
    for (const same of ['T', undefined]) {
      const one = planTable(base({ displayName: same })).input;
      expect(one.name).toBe('T');
      expect('nameAttribute' in one).toBe(false);
    }
    const split = planTable(base({ displayName: 'Other' })).input;
    expect(split.name).toBe('Other');
    expect(split.nameAttribute).toBe('T');
    expect(() => planTable(base({ displayName: 7 }))).toThrow(
      /`displayName` must be a string/,
    );
    expect(() => planTable(base({ displayName: '' }))).toThrow(
      /`displayName` must not be empty/,
    );
  });

  it('carries a column style, part by part', () => {
    const font = { bold: true };
    const planned = planTable(
      base({ columns: [{ name: 'a', style: { font } }, { name: 'b' }] }),
    );
    // The parts come out read and checked, in order.
    expect(planned.styles).toEqual([[['font', font]], undefined]);
    // Nothing given is nothing to put on a cell.
    expect(
      planTable(base({ columns: [{ name: 'a' }, { name: 'b' }] })).styles,
    ).toEqual([undefined, undefined]);
    expect(
      planTable(base({ columns: [{ name: 'a', style: null }, { name: 'b' }] }))
        .styles,
    ).toEqual([undefined, undefined]);
    // A part said to be nothing is a part not given.
    expect(
      planTable(
        base({
          columns: [
            { name: 'a', style: { font, numFmt: null } },
            { name: 'b' },
          ],
        }),
      ).styles,
    ).toEqual([[['font', font]], undefined]);
    // Read once: a getter answering differently each time would be
    // checked on one thing and written with another — and `value` would
    // write over the table's own data.
    let reads = 0;
    const sneaky = {
      font,
      get value() {
        reads += 1;
        return reads === 1 ? undefined : 99;
      },
    };
    expect(() =>
      planTable(
        base({ columns: [{ name: 'a', style: sneaky }, { name: 'b' }] }),
      ),
    ).toThrow(/`value` in a table column's style/u);
    expect(reads).toBe(1);
    // ExcelJS writes whatever key it is handed straight onto the cell, so
    // a misspelt one would land there as a plain property and no format
    // at all (4.4.0, measured 2026-12-20). Named instead.
    expect(() =>
      planTable(base({ columns: [{ name: 'a', style: { fnot: 1 } }] })),
    ).toThrow(/`fnot` in a table column's style/u);
    expect(() =>
      planTable(base({ columns: [{ name: 'a', style: 'bold' }] })),
    ).toThrow(/the style of table column 0 must be an object/u);
  });

  it('names what it cannot carry', () => {
    expect(() =>
      planTable(base({ columns: [{ name: 'a', totalsRowResult: 6 }] })),
    ).toThrow(/`totalsRowResult` in a table column/);
    expect(() => planTable(base({ style: { showBanding: true } }))).toThrow(
      /`showBanding` in a table's style/,
    );
  });

  it('refuses what is no table at all', () => {
    expect(() => planTable(base({ name: '' }))).toThrow(/needs a name/);
    expect(() => planTable(base({ columns: [] }))).toThrow(
      /needs column definitions/,
    );
    expect(() => planTable(base({ rows: 'no' }))).toThrow(
      /needs row definitions/,
    );
    expect(() => planTable(base({ ref: 'nowhere' }))).toThrow(
      /needs a top-left cell/,
    );
    expect(() => planTable(base({ columns: [null], rows: [[1]] }))).toThrow(
      /column 0 of a table must be an object/,
    );
    expect(() =>
      planTable(base({ columns: [{ name: 1 }], rows: [[1]] })),
    ).toThrow(/column 0 of a table must have a name/);
    // A table with no data row is refused before its columns are read:
    // Excel keeps one, and with no header row the range would run
    // backwards (ExcelJS wrote `ref="A2:B1"`, measured 4.4.0,
    // 2026-11-27).
    expect(() => planTable(base({ rows: [] }))).toThrow(/no rows of data/);
  });
});

describe('the table compat reads out of the core', () => {
  const entry = (over: Partial<TableEntry> = {}): TableEntry => ({
    name: 'T',
    ref: 'A1:B4',
    columns: ['a', 'b'],
    totals: [{ label: 'Total' }, { function: 'sum' }],
    headerRow: true,
    totalsRow: true,
    autoFilter: true,
    buttons: [true, true],
    style: {
      name: 'TableStyleDark3',
      firstColumn: false,
      lastColumn: false,
      rowStripes: true,
      columnStripes: false,
    },
    ...over,
  });

  it('gives the model ExcelJS gives for a table it read', () => {
    expect(fromCoreTable(entry())).toEqual({
      name: 'T',
      displayName: 'T',
      tableRef: 'A1:B4',
      // The filter buttons cover the table without its totals row.
      autoFilterRef: 'A1:B3',
      headerRow: true,
      totalsRow: true,
      columns: [
        { name: 'a', filterButton: true, totalsRowLabel: 'Total' },
        { name: 'b', filterButton: true, totalsRowFunction: 'sum' },
      ],
      style: {
        theme: 'TableStyleDark3',
        showFirstColumn: false,
        showLastColumn: false,
        showRowStripes: true,
        showColumnStripes: false,
      },
    });
  });

  it('covers the whole table when there is no totals row', () => {
    const model = fromCoreTable(
      entry({ ref: 'A1:B3', totalsRow: false, totals: [undefined, undefined] }),
    );
    expect(model.autoFilterRef).toBe('A1:B3');
    expect(model.columns).toEqual([
      { name: 'a', filterButton: true },
      { name: 'b', filterButton: true },
    ]);
  });

  it('gives a custom column its formula, and an undrawn table banded rows', () => {
    const model = fromCoreTable(
      entry({
        autoFilter: false,
        // No filter at all, so no column draws a button.
        buttons: [false, false],
        style: undefined,
        totals: [undefined, { function: 'custom', formula: 'ROW()' }],
      }),
    );
    expect(model.columns[1]).toEqual({
      name: 'b',
      filterButton: false,
      totalsRowFunction: 'custom',
      totalsRowFormula: 'ROW()',
    });
    // A part with no `<tableStyleInfo>` names no style, and Excel draws
    // such a table with banded rows (16.115.2 measured, 2026-12-15).
    expect(model.style).toEqual({
      theme: undefined,
      showFirstColumn: false,
      showLastColumn: false,
      showRowStripes: true,
      showColumnStripes: false,
    });
  });

  it('knows a table by the name the file’s `name` says', () => {
    // ExcelJS keys its tables on the `name` attribute, not on
    // `displayName`: for a file saying `name="Internal"
    // displayName="Visible"` its `getTable("Internal")` gave the table
    // and `getTable("Visible")` gave nothing (measured 4.4.0,
    // 2026-11-27). The core keeps `displayName`, the name formulas use.
    const both = entry({ name: 'Visible', nameAttribute: 'Internal' });
    expect(tableName(both)).toBe('Internal');
    expect(tableName(entry())).toBe('T');
    expect(findTable([both], 'internal')?.name).toBe('Visible');
    expect(findTable([both], 'Visible')).toBeUndefined();
    expect(findTable([both], 'nothing')).toBeUndefined();
    const model = fromCoreTable(both);
    expect(model.name).toBe('Internal');
    // ExcelJS gives `name` here as well, because its `displayName` getter
    // reads `displyName` (4.4.0); this says what the file says.
    expect(model.displayName).toBe('Visible');
  });

  it('gives the top-left cell of a range', () => {
    expect(corner('A1:B4')).toBe('A1');
    expect(corner('C2:D4')).toBe('C2');
  });
});
