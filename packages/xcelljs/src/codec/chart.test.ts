import { describe, expect, it } from 'vitest';

import {
  chartRefusal,
  copiedChartPart,
  copiedChartText,
  drawsPivotOf,
  shiftChartText,
} from './chart';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const space = (body: string, prefix = 'c') =>
  `<${prefix}:chartSpace xmlns:${prefix}="${C}">${body}</${prefix}:chartSpace>`;
const rename = (formula: string) => formula.replace(/\bData!/g, "'Data (2)'!");

describe('chart parts', () => {
  it('names the copy where references named the sheet, by namespace', () => {
    const text = space(
      '<c:ser><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>' +
        '<c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f><c:numCache><c:pt><c:v>Data!A1</c:v></c:pt></c:numCache></c:numRef></c:val>' +
        `<c:x xmlns:c="urn:other"><c:f>Data!$C$1</c:f></c:x>` +
        '<c:cat><c:strRef><c:f>Other!$A$1</c:f></c:strRef></c:cat></c:ser>',
    );
    const copied = copiedChartText(text, rename);
    expect(copied).toContain("<c:f>'Data (2)'!$B$1</c:f>");
    expect(copied).toContain("<c:f>'Data (2)'!$A$1:$A$3</c:f>");
    // A cached value, a reference on another sheet and another namespace's
    // <f> are no references of the chart to rewrite.
    expect(copied).toContain('<c:v>Data!A1</c:v>');
    expect(copied).toContain('<c:f>Other!$A$1</c:f>');
    expect(copied).toContain(`<c:x xmlns:c="urn:other"><c:f>Data!$C$1</c:f>`);
    // Nothing to rename: the text as it was.
    expect(copiedChartText(space('<c:ser/>'), rename)).toBe(space('<c:ser/>'));
    // Whatever the prefixes, and CDATA reads as text.
    expect(
      copiedChartText(space('<q:f><![CDATA[Data!]]>$A$1</q:f>', 'q'), rename),
    ).toBe(space(`<q:f>'Data (2)'!$A$1</q:f>`, 'q'));
  });

  it('refuses a reference it cannot rewrite', () => {
    expect(() =>
      copiedChartText(
        space('<c:f>Data!$A$1<c:keep xmlns:c="urn:k"/></c:f>'),
        rename,
      ),
    ).toThrow(/chart reference of it holds elements/);
  });

  it('says what it cannot copy', () => {
    expect(chartRefusal(space('<c:ser/>'))).toBeUndefined();
    expect(chartRefusal('<c:chartSpace')).toMatch(/cannot be read/);
    expect(chartRefusal('<cx:chartSpace xmlns:cx="urn:cx"/>')).toMatch(
      /kind xcelljs does not model/,
    );
    expect(
      chartRefusal(space('<c:externalData r:id="rId1" xmlns:r="urn:r"/>')),
    ).toMatch(/holds data in a part of its own/);
  });

  it('knows when it draws a pivot table of the sheet', () => {
    const source = (body: string) =>
      space(`<c:pivotSource><c:fmtId val="1"/>${body}</c:pivotSource>`);
    expect(drawsPivotOf(source('<c:name>Data!PT1</c:name>'), 'Data')).toBe(
      true,
    );
    // The sheet is read quoted as well as plain, whatever its case.
    expect(drawsPivotOf(source("<c:name>'da ta'!PT1</c:name>"), 'Da Ta')).toBe(
      true,
    );
    // Excel names the workbook by its file name, which is this one's.
    expect(
      drawsPivotOf(source('<c:name>[Book.xlsx]Data!PT1</c:name>'), 'Data'),
    ).toBe(true);
    expect(
      drawsPivotOf(source("<c:name>'[My Book.xlsx]Data'!PT1</c:name>"), 'Data'),
    ).toBe(true);
    for (const name of [
      '<c:name>Other!PT1</c:name>',
      '<c:name>[Book.xlsx]Other!PT1</c:name>',
      // Another workbook's sheet of that name is not this one.
      '<c:name>[1]Data!PT1</c:name>',
      // A workbook named without an end is no name xcelljs reads, and
      // neither is a sheet holding a bracket where none belongs.
      '<c:name>[Book.xlsxData!PT1</c:name>',
      '<c:name>Data]x!PT1</c:name>',
      // A name of no sheet at all.
      '<c:name>PT1</c:name>',
      // Nothing naming a pivot: another namespace's name, and none.
      '<c:name xmlns:c="urn:other">Data!PT1</c:name>',
      '',
    ])
      expect(drawsPivotOf(source(name), 'Data')).toBe(false);
    // A chart drawing no pivot names none.
    expect(drawsPivotOf(space('<c:ser/>'), 'Data')).toBe(false);
  });

  it('knows the parts a chart copy can take as they are', () => {
    expect(
      copiedChartPart(
        'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
      ),
    ).toBe(true);
    expect(
      copiedChartPart(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
      ),
    ).toBe(false);
  });
});

describe('a chart following an edit of the cells it reads', () => {
  const scope = { sheet: 'Data', own: false, order: ['Data', 'Other'] };
  const insert = { axis: 'row', at: 3, count: 1 } as const;
  const series = (reference: string) =>
    space(
      `<c:ser><c:val><c:numRef><c:f>${reference}</c:f>` +
        '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/>' +
        '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>' +
        '<c:pt idx="2"><c:v>3</c:v></c:pt>' +
        // A point xcelljs cannot place is left where it is written.
        '<c:pt idx="?"><c:v>9</c:v></c:pt>' +
        '</c:numCache></c:numRef></c:val></c:ser>',
    );

  it('moves its references and the points it had cached', () => {
    const { text, rest } = shiftChartText(
      series('Data!$B$2:$B$4'),
      insert,
      scope,
    );
    expect(text).toContain('<c:f>Data!$B$2:$B$5</c:f>');
    // The inserted cell takes index 1, which no point has yet.
    expect(text).toContain('<c:ptCount val="4"/>');
    expect(text).toContain('<c:pt idx="0"><c:v>1</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="2"><c:v>2</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="3"><c:v>3</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="?"><c:v>9</c:v></c:pt>');
    // Nothing else of it names the sheet.
    expect(rest.text).not.toContain('data!');
  });

  it('drops the point of a cell a delete takes', () => {
    const { text } = shiftChartText(
      series('Data!$B$2:$B$4'),
      {
        axis: 'row',
        at: 3,
        count: -1,
      },
      scope,
    );
    expect(text).toContain('<c:f>Data!$B$2:$B$3</c:f>');
    expect(text).toContain('<c:ptCount val="2"/>');
    expect(text).toContain('<c:pt idx="0"><c:v>1</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="1"><c:v>3</c:v></c:pt>');
    expect(text).not.toContain('<c:v>2</c:v>');
  });

  it('leaves the points of a reference whose order it does not model', () => {
    // A reference reading nothing keeps the points it had, as Excel keeps
    // them; so does one spanning columns, whose points xcelljs cannot place.
    for (const [reference, moved] of [
      ['Data!$B$2:$B$4', 'Data!#REF!'],
      ['Data!$A$2:$B$4', 'Data!$A$2:$B$5'],
      ['SUM(Data!$B$2:$B$4)', 'SUM(Data!$B$2:$B$5)'],
    ] as const) {
      const { text } = shiftChartText(
        series(reference),
        reference === 'Data!$B$2:$B$4'
          ? { axis: 'row', at: 2, count: -3 }
          : insert,
        scope,
      );
      expect(text).toContain(`<c:f>${moved}</c:f>`);
      expect(text).toContain('<c:ptCount val="3"/>');
      expect(text).toContain('<c:pt idx="2"><c:v>3</c:v></c:pt>');
    }
  });

  it('moves the references Excel 2013 keeps in extensions', () => {
    const text = space(
      '<c:ext xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">' +
        '<c15:filteredSeriesTitle><c15:sqref>Data!$B$9</c15:sqref>' +
        '<c15:f>Data!$B$2:$B$4</c15:f></c15:filteredSeriesTitle></c:ext>',
    );
    const moved = shiftChartText(text, insert, scope);
    expect(moved.text).toContain('<c15:sqref>Data!$B$10</c15:sqref>');
    expect(moved.text).toContain('<c15:f>Data!$B$2:$B$5</c15:f>');
    expect(moved.rest.text).not.toContain('data!');
  });

  it('leaves what it does not move to be refused', () => {
    // A pivot chart names its table; a part that cannot be read is
    // searched as text, like one the parser skips.
    for (const text of [
      space(
        '<c:pivotSource><c:name>[1]Data!PivotTable1</c:name></c:pivotSource>',
      ),
      '<c:chartSpace><c:f>Data!$A$1',
      space('<c:x xmlns:c="urn:other"><c:f>Data!$C$1</c:f></c:x>'),
      // One holding elements is no plain reference, moved or not.
      space('<c:f>Data!$A$1<c:keep xmlns:c="urn:k"/></c:f>'),
    ])
      expect(shiftChartText(text, insert, scope).rest.text).toContain('data!');
  });

  it('says an insert left a reference reading cells it has no point for', () => {
    // A column insert grows a reference reading across columns, and only
    // moves one to the right of it.
    const grown = (reference: string, at: number) =>
      shiftChartText(
        space(`<c:f>${reference}</c:f>`),
        {
          axis: 'col',
          at,
          count: 1,
        },
        scope,
      ).grew;
    expect(grown('Data!$A$2:$C$4', 2)).toBe(true);
    expect(grown('Data!$B$2:$C$4', 1)).toBe(false);
    // One neither side of the move names a range of is taken to have grown.
    expect(grown('(Data!$B$2,Data!$C$4)', 1)).toBe(true);
    // The sheet is read quoted as well as plain, and a reference naming
    // none of it reads no cell of the edited sheet.
    expect(grown("'Data'!$A$2:$C$4", 2)).toBe(true);
    expect(grown('$A$2:$C$4', 2)).toBe(false);
    // Whole columns and rows name a range as well, which an insert of
    // columns always grows when it names rows.
    expect(grown('Data!$1:$1', 2)).toBe(true);
    expect(grown('Data!$A:$C', 2)).toBe(true);
    expect(grown('Data!$A:$A', 2)).toBe(false);
    // Ends that are no whole column or row leave it read as its text.
    for (const reference of [
      'Data!$A:$1',
      'Data!$A:$ZZZ',
      'Data!$1:$9999999',
      'Data!$1:x',
    ])
      expect(grown(reference, 2)).toBe(false);
    // A delete leaves no cell to read without a point.
    expect(
      shiftChartText(
        series('Data!$B$2:$B$4'),
        {
          axis: 'row',
          at: 3,
          count: -1,
        },
        scope,
      ).grew,
    ).toBe(false);
  });

  it('refuses a reference it cannot rewrite', () => {
    expect(() =>
      shiftChartText(
        space('<c:f>Data!$B$4<c:keep xmlns:c="urn:k"/></c:f>'),
        insert,
        scope,
      ),
    ).toThrow(/chart reference of it holds elements/);
    expect(() =>
      shiftChartText(space('<c:f>Data:Other!$B$4</c:f>'), insert, {
        ...scope,
        order: ['Data', 'Other'],
      }),
    ).toThrow(/across sheets/);
  });
});
