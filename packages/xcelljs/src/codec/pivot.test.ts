import type { AxisEdit } from '../model/shift';

import { describe, expect, it } from 'vitest';

import {
  copiedPivotTableText,
  pivotOn,
  shiftPivotCacheText,
  shiftPivotTableText,
} from './pivot';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const cache = (source: string) =>
  `<pivotCacheDefinition xmlns="${MAIN}"><cacheSource type="worksheet">` +
  `${source}</cacheSource><cacheFields count="1">` +
  `<cacheField name="a"/></cacheFields></pivotCacheDefinition>`;
const table = (location: string) =>
  `<pivotTableDefinition xmlns="${MAIN}" name="PT1" cacheId="1">` +
  `${location}<rowFields count="1"><field x="0"/></rowFields>` +
  `</pivotTableDefinition>`;

const insert: AxisEdit = { axis: 'row', at: 3, count: 1 };

describe('a pivot cache following an edit of the cells it reads', () => {
  it('moves the range it takes its data from', () => {
    const { text, rest } = shiftPivotCacheText(
      cache('<worksheetSource ref="A1:C6" sheet="Data"/>'),
      insert,
      'Data',
    );
    expect(text).toContain('<worksheetSource ref="A1:C7" sheet="Data"/>');
    // Its fields and records are left as they are, stale until the pivot
    // is refreshed, as Excel leaves them.
    expect(text).toContain('<cacheField name="a"/>');
    // Nothing else of it names the sheet.
    expect(rest.sheets).toEqual([]);
    expect(rest.text).not.toContain('data');
  });

  it('leaves the range alone when the edit is past it', () => {
    const { text } = shiftPivotCacheText(
      cache('<worksheetSource ref="A1:C6" sheet="Data"/>'),
      { axis: 'row', at: 9, count: 1 },
      'Data',
    );
    expect(text).toContain('<worksheetSource ref="A1:C6" sheet="Data"/>');
  });

  it('reads the sheet name as Excel does, and leaves other sheets alone', () => {
    const moved = (sheet: string, source = `sheet="${sheet}"`) =>
      shiftPivotCacheText(
        cache(`<worksheetSource ref="A1:C6" ${source}/>`),
        insert,
        'Data',
      );
    // The name is matched whatever its case, and is held unquoted.
    expect(moved('DATA').text).toContain('ref="A1:C7"');
    expect(moved("O'Brien", `sheet="O'Brien"`).text).toContain('ref="A1:C6"');
    // Another sheet's source is left as it is, to be refused.
    const other = moved('Other');
    expect(other.text).toContain('ref="A1:C6"');
    expect(other.rest.sheets).toEqual(['other']);
  });

  it('leaves a range it cannot read, and one that is all deleted', () => {
    // A whole-column source is no range xcelljs reads: left to be refused.
    const whole = shiftPivotCacheText(
      cache('<worksheetSource ref="A:C" sheet="Data"/>'),
      insert,
      'Data',
    );
    expect(whole.text).toContain('ref="A:C"');
    expect(whole.rest.sheets).toEqual(['data']);
    // Excel leaves a range whose cells are all deleted as it is written.
    const gone = shiftPivotCacheText(
      cache('<worksheetSource ref="A1:C6" sheet="Data"/>'),
      { axis: 'row', at: 1, count: -6 },
      'Data',
    );
    expect(gone.text).toContain('ref="A1:C6"');
    expect(gone.rest.sheets).toEqual([]);
  });

  it('leaves a source reading another workbook, which this sheet is not', () => {
    const R =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const { text, rest } = shiftPivotCacheText(
      cache(
        `<worksheetSource xmlns:r="${R}" r:id="rId1" ref="A1:C6" sheet="Data"/>`,
      ),
      insert,
      'Data',
    );
    expect(text).toContain('ref="A1:C6"');
    // It is left to be refused, like any source xcelljs does not move.
    expect(rest.sheets).toEqual(['data']);
  });

  it('leaves a source naming a table or a defined name', () => {
    // The table follows the edit itself, and the source keeps naming it.
    const { text, rest } = shiftPivotCacheText(
      cache('<worksheetSource name="TabA" sheet="Data"/>'),
      insert,
      'Data',
    );
    expect(text).toContain('<worksheetSource name="TabA" sheet="Data"/>');
    expect(rest.sheets).toEqual([]);
  });

  it('leaves a part it cannot read to be refused', () => {
    const { text, rest } = shiftPivotCacheText(
      '<pivotCacheDefinition><worksheetSource ref="A1:C6" sheet="Data"',
      insert,
      'Data',
    );
    expect(text).toContain('ref="A1:C6"');
    expect(rest.sheets).toEqual(['data']);
  });
});

describe('a copy of a pivot table for a copy of its sheet', () => {
  const XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';

  it('takes the text as it is, without the revision ids', () => {
    const text =
      `<pivotTableDefinition xmlns="${MAIN}" xmlns:xr="${XR}" ` +
      `xr:uid="{AB}" name="PT1" cacheId="1">` +
      `<location ref="A3:B6"/><pivotFields xr:uid="{CD}" count="1"/>` +
      `</pivotTableDefinition>`;
    const copied = copiedPivotTableText(text);
    expect(copied).not.toContain('uid=');
    // Everything else is the original's: the copy reads the same cache,
    // sits on the same cells, and keeps the name, which is the sheet's to
    // hold rather than the workbook's.
    expect(copied).toContain('name="PT1" cacheId="1"');
    expect(copied).toContain('<location ref="A3:B6"/>');
    expect(copied).toContain('<pivotFields count="1"/>');
  });

  it('leaves a part holding no revision id as it is', () => {
    const text = table('<location ref="A3:B6"/>');
    expect(copiedPivotTableText(text)).toBe(text);
    // An attribute of another namespace ending in `uid` is not one.
    const other = `<pivotTableDefinition xmlns="${MAIN}" xmlns:q="urn:q" q:uid="{AB}"/>`;
    expect(copiedPivotTableText(other)).toBe(other);
  });
});

describe('a pivot table following an edit of the sheet it is on', () => {
  const location =
    '<location ref="A3:B6" firstHeaderRow="1" firstDataRow="1"/>';
  const moved = (text: string, edit = insert) =>
    shiftPivotTableText(text, edit);

  it('moves where it sits, keeping the offsets it reads from there', () => {
    // An insert at its first row pushes the whole of it down.
    const down = moved(table(location));
    expect(down).toEqual({
      text: table(
        '<location ref="A4:B7" firstHeaderRow="1" firstDataRow="1"/>',
      ),
    });
    // An edit after it leaves it where it is.
    expect(moved(table(location), { axis: 'row', at: 7, count: 1 })).toEqual({
      text: table(location),
    });
    // Columns move it the same way.
    expect(moved(table(location), { axis: 'col', at: 1, count: 1 })).toEqual({
      text: table(
        '<location ref="B3:C6" firstHeaderRow="1" firstDataRow="1"/>',
      ),
    });
  });

  it('refuses an edit cutting through it, as Excel refuses one', () => {
    const cut = /cut through a pivot table/;
    for (const edit of [
      { axis: 'row', at: 4, count: 1 },
      { axis: 'row', at: 6, count: 1 },
      { axis: 'row', at: 3, count: -1 },
      { axis: 'row', at: 1, count: -3 },
      { axis: 'col', at: 1, count: -1 },
      { axis: 'col', at: 2, count: 1 },
    ] as const)
      expect(moved(table(location), edit)).toEqual({
        refusal: expect.stringMatching(cut),
      });
    // One taking every cell it is on is refused as well, before the cut
    // rule can be read as leaving it somewhere.
    expect(moved(table(location), { axis: 'row', at: 1, count: -8 })).toEqual({
      refusal: expect.stringMatching(cut),
    });
  });

  it('counts the page fields above it as part of it, as Excel does', () => {
    // Excel reads `ref` as the pivot without its page (filter) fields,
    // which take `rowPageCount` rows above it with a blank line between:
    // a pivot written at `A5:B8` with one filter row holds rows 3 to 8
    // (Excel 16.115, 2026-11-19).
    const at = (ref: string, counts = 'rowPageCount="1" colPageCount="1"') =>
      table(`<location ref="${ref}" ${counts}/>`);
    const page = at('A5:B8');
    const goes = (edit: AxisEdit, ref: string) =>
      expect(moved(page, edit)).toEqual({ text: at(ref) });
    // Above the filter line, and at it: the whole of it follows.
    goes({ axis: 'row', at: 2, count: 1 }, 'A6:B9');
    goes({ axis: 'row', at: 3, count: 1 }, 'A6:B9');
    goes({ axis: 'row', at: 1, count: -1 }, 'A4:B7');
    goes({ axis: 'row', at: 2, count: -1 }, 'A4:B7');
    goes({ axis: 'col', at: 1, count: 1 }, 'B5:C8');
    // Below it, nothing moves.
    expect(moved(page, { axis: 'row', at: 20, count: 1 })).toEqual({
      text: page,
    });
    // Between the filters and the table, inside the table, and taking a
    // filter line: Excel declines each.
    for (const edit of [
      { axis: 'row', at: 4, count: 1 },
      { axis: 'row', at: 5, count: 1 },
      { axis: 'row', at: 3, count: -1 },
      { axis: 'row', at: 4, count: -1 },
    ] as const)
      expect(moved(page, edit)).toEqual({
        refusal: expect.stringMatching(/cut through a pivot table/),
      });
    // Excel reckons the lines from `rowPageCount` alone, however many
    // `<pageField>` the part writes: two of them take two lines.
    const two = 'rowPageCount="2"';
    expect(moved(at('A5:B8', two), { axis: 'row', at: 3, count: 1 })).toEqual({
      refusal: expect.stringMatching(/cut through a pivot table/),
    });
    expect(moved(at('A5:B8', two), { axis: 'row', at: 2, count: 1 })).toEqual({
      text: at('A6:B9', two),
    });
    // An edit leaving the filters nowhere to sit is refused as one taking
    // the cells it is on.
    expect(
      moved(at('A1048575:B1048576'), { axis: 'row', at: 1, count: 1 }),
    ).toEqual({ refusal: expect.stringMatching(/take the cells/) });
  });

  it('refuses the page-field shapes it has not measured', () => {
    // Page fields without a row count say nothing about where they sit.
    const fields =
      '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields>';
    for (const counts of ['', ' colPageCount="1"'])
      expect(moved(table(`<location ref="A5:B8"${counts}/>${fields}`))).toEqual(
        { refusal: expect.stringMatching(/how many rows/) },
      );
    // Filters that would sit above the sheet's first row.
    expect(moved(table('<location ref="A2:B8" rowPageCount="1"/>'))).toEqual({
      refusal: expect.stringMatching(/above the first row/),
    });
    // A filter is drawn as a pair of cells, its name and what it is set
    // to, so one on a pivot a single column wide reaches past it, and so
    // does a second row of them beside the first.
    for (const written of [
      '<location ref="A5:A8" rowPageCount="1"/>',
      '<location ref="A5:B8" rowPageCount="1" colPageCount="2"/>',
    ]) {
      expect(moved(table(written))).toEqual({
        refusal: expect.stringMatching(/reaching past the columns/),
      });
      expect(pivotOn(table(written), 'row', 1, 9)).toBe(true);
    }
    // Counts that are not whole numbers of lines say nothing: a part
    // writing one is refused rather than moved by it.
    for (const written of [
      '<location ref="A5:B8" rowPageCount="x"/>',
      '<location ref="A5:B8" rowPageCount="1.5"/>',
      '<location ref="A5:B8" rowPageCount="1" colPageCount="-1"/>',
    ]) {
      expect(moved(table(written))).toEqual({
        refusal: expect.stringMatching(/how many lines/),
      });
      expect(pivotOn(table(written), 'row', 1, 1)).toBe(true);
    }
    // A count of none and no field of its own is no page field: an
    // insert at its first row pushes it down, as Excel pushes it.
    expect(
      moved(table('<location ref="A3:B6" rowPageCount="0"/><pageFields/>')),
    ).toEqual({
      text: table('<location ref="A4:B7" rowPageCount="0"/><pageFields/>'),
    });
  });

  it('moves every place a compatibility block writes, or refuses them', () => {
    const both = (one: string, two: string) =>
      table(
        '<mc:AlternateContent' +
          ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
          ' xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">' +
          `<mc:Choice Requires="x15">${one}</mc:Choice>` +
          `<mc:Fallback>${two}</mc:Fallback></mc:AlternateContent>`,
      );
    const where = (ref: string) =>
      `<location ref="${ref}" firstHeaderRow="1"/>`;
    expect(moved(both(where('A3:B6'), where('A3:B6')))).toEqual({
      text: both(where('A4:B7'), where('A4:B7')),
    });
    // Branches that disagree are refused before half of them is moved.
    for (const other of [
      where('A3:B7'),
      '<location ref="A3:B6" firstHeaderRow="1" rowPageCount="1"/>',
      '<location ref="A3:B6" firstHeaderRow="1" colPageCount="1"/>',
    ])
      expect(moved(both(where('A3:B6'), other))).toEqual({
        refusal: expect.stringMatching(/more than one place/),
      });
    // One of them that cannot be read is refused as any other is.
    expect(moved(both(where('A3:B6'), '<location/>'))).toEqual({
      refusal: expect.stringMatching(/does not say where it is/),
    });
  });

  it('keeps the rows and columns it takes at the sheet’s edge', () => {
    // A pivot holds the cells it is drawn on, so it moves whole: a range
    // reference would keep its end on the last row instead.
    expect(
      moved(table('<location ref="A1048573:B1048576"/>'), {
        axis: 'row',
        at: 1,
        count: -1,
      }),
    ).toEqual({ text: table('<location ref="A1048572:B1048575"/>') });
    expect(
      moved(table('<location ref="XFC1:XFD4"/>'), {
        axis: 'col',
        at: 1,
        count: -1,
      }),
    ).toEqual({ text: table('<location ref="XFB1:XFC4"/>') });
    // An insert leaving it nowhere to sit is refused.
    expect(
      moved(table('<location ref="A1048573:B1048576"/>'), {
        axis: 'row',
        at: 1,
        count: 1,
      }),
    ).toEqual({ refusal: expect.stringMatching(/take the cells/) });
    expect(
      moved(table('<location ref="XFC1:XFD4"/>'), {
        axis: 'col',
        at: 1,
        count: 1,
      }),
    ).toEqual({ refusal: expect.stringMatching(/take the cells/) });
  });

  it('says which rows and columns it sits on, for copies of them', () => {
    const where = table(location);
    expect(pivotOn(where, 'row', 1, 2)).toBe(false);
    expect(pivotOn(where, 'row', 2, 3)).toBe(true);
    expect(pivotOn(where, 'row', 6, 9)).toBe(true);
    expect(pivotOn(where, 'row', 7, 9)).toBe(false);
    expect(pivotOn(where, 'col', 1, 1)).toBe(true);
    expect(pivotOn(where, 'col', 3, 4)).toBe(false);
    // The filter lines above a pivot holding page fields are rows it
    // sits on: one written at `A5:B8` with a filter row sits on row 3.
    const filtered = table('<location ref="A5:B8" rowPageCount="1"/>');
    expect(pivotOn(filtered, 'row', 3, 3)).toBe(true);
    expect(pivotOn(filtered, 'row', 1, 2)).toBe(false);
    // One whose place cannot be read counts as sitting there.
    expect(pivotOn('<pivotTableDefinition><location', 'row', 1, 1)).toBe(true);
    expect(pivotOn(table(''), 'row', 1, 1)).toBe(true);
  });

  it('refuses what it cannot read', () => {
    expect(moved('<pivotTableDefinition><location ref="A3:B6"')).toEqual({
      refusal: expect.stringMatching(/cannot be read/),
    });
    expect(moved(table(''))).toEqual({
      refusal: expect.stringMatching(/does not say where it is/),
    });
    expect(moved(table('<location ref="A:B"/>'))).toEqual({
      refusal: expect.stringMatching(/does not say where it is/),
    });
    expect(moved(table('<location firstHeaderRow="1"/>'))).toEqual({
      refusal: expect.stringMatching(/does not say where it is/),
    });
    // An insert pushing it past the sheet's last row leaves nowhere for it.
    expect(
      moved(table('<location ref="A1048570:B1048576"/>'), {
        axis: 'row',
        at: 1,
        count: 10,
      }),
    ).toEqual({ refusal: expect.stringMatching(/take the cells/) });
    // A `<location>` of another namespace is not the one it reads.
    expect(moved(table('<location xmlns="urn:other" ref="A3:B6"/>'))).toEqual({
      refusal: expect.stringMatching(/does not say where it is/),
    });
  });
});
