import type { CellRange } from '../model/address';

import { describe, expect, it } from 'vitest';

import { parseRange } from '../model/address';
import { cpuMillis } from '../testing/cpu';
import { WriteError } from '../util/errors';
import { shrinkCfExtensions } from './cf-extensions';
import {
  type CfRule,
  ConditionalFormats,
  readExtensions,
} from './conditional-formats';
import { NS_MAIN, Spelling } from './namespace';
import { Scope } from './scope';

const ns = Spelling.DEFAULT;
const r = (text: string) => parseRange(text)!;

const SCALE =
  '<conditionalFormatting sqref="B2:D4"><cfRule type="colorScale" priority="1"><colorScale>' +
  '<cfvo type="min" val="0"/><cfvo type="percentile" val="50"/><cfvo type="max" val="0"/>' +
  '<color rgb="ff0000ff"/><color theme="4"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>';
const MIXED =
  '<conditionalFormatting sqref="A1:A9 C1" pivot="1" xmlns:z="urn:z">' +
  '<cfRule type="cellIs" dxfId="0" priority="3" stopIfTrue="1" operator="between"><formula>1</formula><formula>A1&lt;9</formula></cfRule>' +
  '<cfRule type="top10" priority="4" rank="5" percent="1" bottom="0"/>' +
  '<cfRule type="aboveAverage" priority="5" aboveAverage="0" equalAverage="1" stdDev="2"/>' +
  '<cfRule type="dataBar" priority="6"><dataBar showValue="0"><cfvo type="min"/><cfvo type="formula" val="$Z$1"/><color rgb="FF638EC6"/></dataBar></cfRule>' +
  '<cfRule type="iconSet" priority="7"><iconSet iconSet="3Flags" showValue="0" reverse="1"><cfvo type="percent" val="0"/><cfvo type="num" val="5" gte="0"/><cfvo type="odd" val="9"/></iconSet></cfRule>' +
  '<cfRule type="timePeriod" priority="8" timePeriod="today" text="t"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule>' +
  '<cfRule type="odd" priority="2"/><cfRule/><z:x/></conditionalFormatting>';

describe('ConditionalFormats', () => {
  it('reads every element and rule, in file order', () => {
    const table = new ConditionalFormats([SCALE, MIXED], ns, () => undefined);
    const [scale, mixed] = table.list();
    expect(scale!.ranges).toEqual(['B2:D4']);
    expect(scale!.rules).toEqual([
      {
        type: 'colorScale',
        priority: 1,
        formulas: [],
        colorScale: {
          thresholds: [
            { type: 'min', value: '0' },
            { type: 'percentile', value: '50' },
            { type: 'max', value: '0' },
          ],
          colors: [{ rgb: 'FF0000FF' }, { theme: 4 }, { rgb: 'FF63BE7B' }],
        },
      },
    ]);
    expect(mixed!.ranges).toEqual(['A1:A9', 'C1']);
    expect(mixed!.rules).toEqual([
      {
        type: 'cellIs',
        priority: 3,
        dxfId: 0,
        stopIfTrue: true,
        operator: 'between',
        formulas: ['1', 'A1<9'],
      },
      {
        type: 'top10',
        priority: 4,
        rank: 5,
        percent: true,
        bottom: false,
        formulas: [],
      },
      {
        type: 'aboveAverage',
        priority: 5,
        aboveAverage: false,
        equalAverage: true,
        stdDev: 2,
        formulas: [],
      },
      {
        type: 'dataBar',
        priority: 6,
        formulas: [],
        dataBar: {
          thresholds: [{ type: 'min' }, { type: 'formula', value: '$Z$1' }],
          color: { rgb: 'FF638EC6' },
          showValue: false,
        },
      },
      {
        type: 'iconSet',
        priority: 7,
        formulas: [],
        iconSet: {
          iconSet: '3Flags',
          thresholds: [
            { type: 'percent', value: '0' },
            { type: 'num', value: '5', gte: false },
            { type: 'num', value: '9' }, // unknown types read as numbers
          ],
          showValue: false,
          reverse: true,
        },
      },
      {
        type: 'timePeriod',
        priority: 8,
        timePeriod: 'today',
        text: 't',
        formulas: ['FLOOR(A1,1)=TODAY()'],
      },
      { type: 'expression', priority: 2, formulas: [] }, // unknown type
      { type: 'expression', priority: 0, formulas: [] },
    ]);
    expect(table.isModified).toBe(false);
    expect(table.changes(Scope.of(ns))).toEqual({
      replaced: new Map(),
      added: '',
    });
  });

  it('gives new rules priorities after every existing one, x14 included', () => {
    const table = new ConditionalFormats(
      [SCALE],
      ns,
      () =>
        '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="12" id="{1}"/></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>',
    );
    expect(table.takePriority()).toBe(13);
    expect(table.takePriority()).toBe(14);
    expect(new ConditionalFormats([], ns, () => undefined).takePriority()).toBe(
      1,
    );
  });

  it('says the cells of the Excel 2010 formats no rule here twins', () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const written = (ids: readonly (string | undefined)[]) =>
      `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
      ids
        .map(
          (id, at) =>
            `<x14:conditionalFormatting xmlns:xm="${XM}">` +
            `<x14:cfRule type="iconSet" priority="${at + 1}"${id === undefined ? '' : ` id="${id}"`}/>` +
            `<xm:sqref>B${at + 2}:B${at + 3}</xm:sqref></x14:conditionalFormatting>`,
        )
        .join('') +
      '</x14:conditionalFormattings></ext></extLst>';
    // A format whose rule no 2007 rule names holds something Excel 2007
    // cannot spell — an icon set of its own icons, say — and nothing here
    // reads what it is.
    expect(
      new ConditionalFormats([], ns, () => written(['{A}'])).extendedOnly(),
    ).toEqual(['B2:B3']);
    expect(
      new ConditionalFormats([], ns, () => written([undefined])).extendedOnly(),
    ).toEqual(['B2:B3']);
    expect(
      new ConditionalFormats([], ns, () => undefined).extendedOnly(),
    ).toEqual([]);
    // One a rule of the sheet is the twin of is read as that rule.
    const twinned =
      '<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1">' +
      `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}">` +
      '<x14:id>{A}</x14:id></ext></extLst></cfRule></conditionalFormatting>';
    expect(
      new ConditionalFormats([twinned], ns, () =>
        written(['{A}', '{B}']),
      ).extendedOnly(),
    ).toEqual(['B3:B4']);
    // Once the rule that twinned it is gone, nothing here names it.
    const table = new ConditionalFormats([twinned], ns, () => written(['{A}']));
    table.remove({ top: 1, bottom: 3, left: 1, right: 1 });
    expect(table.extendedOnly()).toEqual(['B2:B3']);

    // One element holds the Excel 2010 half of several rules, and a twin
    // beside one that has none says nothing about that one: ExcelJS
    // writes a data bar (twinned) and an icon set of its own icons (not)
    // into one element (measured 4.4.0, 2026-11-27).
    const together =
      `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="dataBar" priority="1" id="{A}"/>' +
      '<x14:cfRule type="iconSet" priority="2" id="{B}"/>' +
      '<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>' +
      '</x14:conditionalFormattings></ext></extLst>';
    expect(
      new ConditionalFormats([twinned], ns, () => together).extendedOnly(),
    ).toEqual(['A1:A5']);
    // Every rule of it twinned, and there is nothing left to say.
    expect(
      new ConditionalFormats(
        [twinned, twinned.replace('{A}', '{B}')],
        ns,
        () => together,
      ).extendedOnly(),
    ).toEqual([]);
  });

  it('copies an Excel 2010 rule that is not named', () => {
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const written =
      `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="dataBar" priority="3"/>' +
      '<xm:sqref>B2:B3</xm:sqref></x14:conditionalFormatting>' +
      '</x14:conditionalFormattings></ext></extLst>';
    const table = new ConditionalFormats([], ns, () => written);
    const band = { top: 2, bottom: 3, left: 1, right: 16384 };
    expect(table.checkCopy(band, 5, 0)).toBeUndefined();
    const changes = table.copy(band, 5, 0)!;
    expect(changes.copies).toHaveLength(1);
    expect(changes.copies[0]!.ranges).toEqual([
      { top: 7, bottom: 8, left: 2, right: 2 },
    ]);
    // It is named here, and numbered before the rule it was copied from.
    expect(changes.copies[0]!.ids[0]).toMatch(/^\{[0-9A-F-]+\}$/);
    expect(changes.copies[0]!.priorities).toEqual([1]);
    expect(changes.priorities.get(0)).toEqual([2]);
  });

  it('writes new elements with every part of a rule', () => {
    const table = new ConditionalFormats([], ns, () => undefined);
    const rules: CfRule[] = [
      {
        type: 'cellIs',
        priority: 1,
        dxfId: 2,
        stopIfTrue: true,
        operator: 'lessThan',
        formulas: ['"a<b"'],
      },
      {
        type: 'aboveAverage',
        priority: 2,
        aboveAverage: false,
        equalAverage: true,
        stdDev: 1,
        formulas: [],
      },
      {
        type: 'top10',
        priority: 3,
        rank: 3,
        percent: true,
        bottom: true,
        formulas: [],
      },
      {
        type: 'containsText',
        priority: 4,
        operator: 'containsText',
        text: 'x',
        timePeriod: 'today',
        formulas: ['NOT(ISERROR(SEARCH("x",A1)))'],
      },
      {
        type: 'dataBar',
        priority: 5,
        formulas: [],
        dataBar: {
          thresholds: [{ type: 'min' }, { type: 'max' }],
          color: { rgb: 'FF638EC6' },
          showValue: false,
        },
      },
      {
        type: 'dataBar',
        priority: 6,
        formulas: [],
        dataBar: { thresholds: [{ type: 'min' }, { type: 'max' }] },
      },
      {
        type: 'iconSet',
        priority: 7,
        formulas: [],
        iconSet: {
          iconSet: '3Arrows',
          thresholds: [
            { type: 'percent', value: '0' },
            { type: 'percent', value: '33', gte: false },
            { type: 'percent', value: '67' },
          ],
          showValue: true,
          reverse: true,
        },
      },
      {
        type: 'colorScale',
        priority: 8,
        formulas: [],
        colorScale: {
          thresholds: [{ type: 'min' }, { type: 'max' }],
          colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }],
        },
      },
      { type: 'duplicateValues', priority: 9, formulas: [] },
    ];
    table.add([r('A1:A9'), r('C1')], rules);
    expect(table.isModified).toBe(true);
    const { added } = table.changes(Scope.of(ns));
    expect(added).toBe(
      '<conditionalFormatting sqref="A1:A9 C1">' +
        '<cfRule type="cellIs" dxfId="2" priority="1" stopIfTrue="1" operator="lessThan"><formula>"a&lt;b"</formula></cfRule>' +
        '<cfRule type="aboveAverage" priority="2" aboveAverage="0" stdDev="1" equalAverage="1"/>' +
        '<cfRule type="top10" priority="3" percent="1" bottom="1" rank="3"/>' +
        '<cfRule type="containsText" priority="4" operator="containsText" text="x" timePeriod="today"><formula>NOT(ISERROR(SEARCH("x",A1)))</formula></cfRule>' +
        '<cfRule type="dataBar" priority="5"><dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>' +
        '<cfRule type="dataBar" priority="6"><dataBar><cfvo type="min"/><cfvo type="max"/></dataBar></cfRule>' +
        '<cfRule type="iconSet" priority="7"><iconSet iconSet="3Arrows" showValue="1" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33" gte="0"/><cfvo type="percent" val="67"/></iconSet></cfRule>' +
        '<cfRule type="colorScale" priority="8"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>' +
        '<cfRule type="duplicateValues" priority="9"/>' +
        '</conditionalFormatting>',
    );
    // Hidden SpreadsheetML: the element declares it, its children inherit it.
    const hidden = Scope.of(ns).enter([{ name: 'xmlns', value: 'urn:other' }]);
    expect(table.changes(hidden).added).toMatch(
      new RegExp(
        `^<conditionalFormatting xmlns="${NS_MAIN}" sqref="A1:A9 C1"><cfRule type="cellIs"`,
      ),
    );
  });

  it('shrinks or removes elements, keeping their markup', () => {
    const table = new ConditionalFormats([SCALE, MIXED], ns, () => undefined);
    expect(table.remove(r('Z99')).changed).toBe(false);
    expect(table.isModified).toBe(false);
    // MIXED has relative formulas: removing its top-left cell is refused,
    // and nothing changes.
    expect(() => table.remove(r('A1:D4'))).toThrow(WriteError);
    expect(table.list()[0]!.ranges).toEqual(['B2:D4']);
    expect(table.remove(r('C1')).changed).toBe(true); // A1 stays the corner
    expect(table.remove(r('B2:D2')).changed).toBe(true); // a color scale has no formulas
    const { replaced } = table.changes(Scope.of(ns));
    expect(replaced.get(0)).toBe(
      SCALE.replace('sqref="B2:D4"', 'sqref="B3:D4"'),
    );
    expect(replaced.get(1)).toBe(
      MIXED.replace('sqref="A1:A9 C1"', 'sqref="A1:A9"'),
    );
    expect(table.remove(r('A1:D9')).changed).toBe(true);
    expect(table.list()).toEqual([]);
    expect([...table.changes(Scope.of(ns)).replaced.values()]).toEqual([
      '',
      '',
    ]);
    expect(table.remove(r('A1:D9')).changed).toBe(false); // already gone
  });

  it('counts threshold formulas as references', () => {
    const table = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="A1:A9"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="A1"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(() => table.remove(r('A1'))).toThrow(/relative/);
    const added = new ConditionalFormats([], ns, () => undefined);
    added.add(
      [r('A1:A9')],
      [
        {
          type: 'iconSet',
          priority: 1,
          formulas: [],
          iconSet: {
            thresholds: [{ type: 'percent', value: '0' }, { type: 'formula' }],
          },
        },
      ],
    );
    expect(() => added.remove(r('A1'))).toThrow(/relative/);
  });
});

describe('Excel 2010 rules and removals at scale', () => {
  const bar =
    '<conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>' +
    '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>';
  const plain =
    '<conditionalFormatting sqref="C1:C9"><cfRule type="duplicateValues" priority="2"/></conditionalFormatting>';
  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
  const extLst =
    `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}">` +
    '<x14:cfRule type="dataBar" priority="3" id="{1}"/><xm:sqref>A1:A9 E1:E9</xm:sqref>' +
    '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';

  it('takes the Excel 2010 rules with a removal', () => {
    const cells = (
      markup: string,
      changes: ReadonlyMap<number, readonly CellRange[]>,
    ) => shrinkCfExtensions(markup, changes, ns.bindings);
    const table = new ConditionalFormats([bar, plain], ns, () => extLst);
    const some = table.remove(r('A5'));
    expect(some.changed).toBe(true);
    expect(cells(extLst, some.extensions)).toContain(
      '<xm:sqref>A1:A4 A6:A9 E1:E9</xm:sqref>',
    );
    expect(table.list().map((e) => e.ranges)).toEqual([
      ['A1:A4', 'A6:A9'],
      ['C1:C9'],
    ]);
    // Cells only the `<extLst>` has a rule on change it alone.
    const alone = new ConditionalFormats([plain], ns, () => extLst);
    const away = alone.remove(r('E1:E9'));
    expect(away.changed).toBe(true);
    expect(cells(extLst, away.extensions)).toContain(
      '<xm:sqref>A1:A9</xm:sqref>',
    );
    // The last rule takes the extension list with it.
    const gone = new ConditionalFormats([plain], ns, () => extLst).remove(
      r('A1:E9'),
    );
    // Its wrapper goes with it; an extension xcelljs does not know is
    // kept, as it is on an edit.
    const left = cells(extLst, gone.extensions);
    expect(left).not.toContain('conditionalFormattings');
    expect(left).toContain('<ext xmlns:x14=');
    // A rule the `<extLst>` has nothing on is removed on its own.
    const kept = new ConditionalFormats([bar, plain], ns, () => extLst).remove(
      r('C1:C9'),
    );
    expect(kept.changed).toBe(true);
    expect(kept.extensions.size).toBe(0);
    expect(table.takePriority()).toBe(4);
  });

  it('reads x14 priorities as decoded values under any prefix', () => {
    const ext = (prefix: string, priority: string) =>
      `<extLst><ext xmlns:${prefix}="${X14}"><${prefix}:conditionalFormattings><${prefix}:conditionalFormatting>` +
      `<${prefix}:cfRule type="dataBar" priority="${priority}" id="{1}"/>` +
      `</${prefix}:conditionalFormatting></${prefix}:conditionalFormattings></ext></extLst>`;
    for (const markup of [
      ext('x14', '&#49;'),
      ext('확장', '7'),
      ext('x14', '&#x39;'),
    ]) {
      const expected = markup.includes('&#49;')
        ? 2
        : markup.includes('&#x39;')
          ? 10
          : 8;
      expect(new ConditionalFormats([], ns, () => markup).takePriority()).toBe(
        expected,
      );
    }
    // A cfRule outside a conditional format, or in another namespace, does not count.
    expect(
      readExtensions(
        `<extLst xmlns:x14="${X14}"><x14:cfRule priority="50"/><x14:conditionalFormatting><z:cfRule xmlns:z="urn:z" priority="60"/><x14:cfRule priority="odd"/></x14:conditionalFormatting></extLst>`,
        new Map(),
      ).priority,
    ).toBe(0);
    // A rule under a compatibility wrapper is one of the format's, and
    // the number it writes is one the sheet has given out; one written
    // inside another rule is not read, as it is not moved either.
    expect(
      readExtensions(
        `<extLst xmlns:x14="${X14}" xmlns:mc="urn:mc"><x14:conditionalFormatting>` +
          '<mc:AlternateContent><mc:Choice Requires="x14">' +
          '<x14:cfRule priority="5"/></mc:Choice></mc:AlternateContent>' +
          '<x14:cfRule priority="3"><x14:nested><x14:cfRule priority="90"/>' +
          '</x14:nested></x14:cfRule></x14:conditionalFormatting></extLst>',
        new Map(),
      ).priority,
    ).toBe(5);
  });

  // The same data bar, with the prefix of its `<x14:id>` declared on the
  // rule — which is what a file names its Excel 2010 twin with.
  const named = bar.replace('<ext uri=', `<ext xmlns:x14="${X14}" uri=`);

  it('takes a whole element away, and its Excel 2010 rule with it', () => {
    const table = new ConditionalFormats([named, plain], ns, () => extLst);
    // Nothing named, nothing done: the file is left to be written again
    // as it stands.
    expect(table.removeElements([]).changed).toBe(false);
    expect(table.isModified).toBe(false);
    // An Excel 2010 rule of its own, beside none of these elements.
    const another = extLst.replace(
      '</x14:conditionalFormattings>',
      '<x14:conditionalFormatting xmlns:xm="' +
        XM +
        '"><x14:cfRule type="iconSet" priority="4" id="{9}"/>' +
        '<xm:sqref>G1:G9</xm:sqref></x14:conditionalFormatting>' +
        '</x14:conditionalFormattings>',
    );
    const gone = new ConditionalFormats(
      [named, plain],
      ns,
      () => another,
    ).removeElements([0]);
    expect(gone.changed).toBe(true);
    expect(table.removeElements([0]).changed).toBe(true);
    expect(table.list().map((e) => e.ranges)).toEqual([['C1:C9']]);
    // The Excel 2010 half of the data bar goes whole — its other cells
    // (E1:E9) are the bar's too, and the bar is what went — and the one
    // beside no element of this sheet is left where it is.
    const left = shrinkCfExtensions(another, gone.extensions, ns.bindings);
    expect(left).not.toContain('{1}');
    expect(left).toContain('id="{9}"');
    // Cells are not touched, so an element over the same ones stays.
    const twice = new ConditionalFormats([plain, plain], ns, () => undefined);
    expect(twice.removeElements([1]).changed).toBe(true);
    expect(twice.list()).toHaveLength(1);
  });

  it('says which element it was asked for and leaves them all', () => {
    const table = new ConditionalFormats([named, plain], ns, () => extLst);
    expect(() => table.removeElements([0, 2])).toThrow(
      /this sheet has no conditional formatting 2: it has 2/,
    );
    expect(() => table.removeElements([-1])).toThrow(
      /this sheet has no conditional formatting -1/,
    );
    expect(table.list()).toHaveLength(2);
    expect(table.isModified).toBe(false);
  });

  it('parts an Excel 2010 rule from the rules that stay', () => {
    const pair =
      `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="dataBar" priority="3" id="{1}"/>' +
      '<x14:cfRule type="dataBar" priority="4" id="{2}"/><xm:sqref>A1:A9</xm:sqref>' +
      '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';
    const other = named
      .replace('sqref="A1:A9"', 'sqref="B1:B9"')
      .replace('{1}', '{2}');
    const table = new ConditionalFormats([named, other], ns, () => pair);
    // Only its own half goes; the element and the other rule stay.
    const one = table.removeElements([0]);
    expect(one.changed).toBe(true);
    expect(one.extensions.size).toBe(0);
    expect([...one.drops]).toEqual([[0, [0]]]);
    expect(table.list()).toHaveLength(1);
    // The element goes whole once its last rule is named too.
    const rest = new ConditionalFormats([named, other], ns, () => pair);
    expect(rest.removeElements([0, 1]).changed).toBe(true);
    expect(rest.list()).toHaveLength(0);
    // Two elements naming one Excel 2010 rule leave it only one of them
    // to follow, so nothing is taken at all. A rule with a number of its
    // own is a rule of its own, so this one has none.
    const both = new ConditionalFormats(
      [named, named.replace('sqref="A1:A9"', 'sqref="B1:B9"')],
      ns,
      () => extLst.replace(' priority="3"', ''),
    );
    expect(() => both.removeElements([0])).toThrow(
      /two of its conditional formats are written beside one Excel 2010 rule/,
    );
    expect(both.list()).toHaveLength(2);
    // With the number it is written with — the shape Excel and ExcelJS
    // write — that rule is a rule of its own, which the pair check does
    // not weigh; the element left naming it does.
    const numbered = new ConditionalFormats(
      [named, named.replace('sqref="A1:A9"', 'sqref="B1:B9"')],
      ns,
      () => extLst,
    );
    expect(() => numbered.removeElements([0])).toThrow(
      /\(x14\) \{1\} of it is named by the rules over B1:B9, which stay/,
    );
    expect(numbered.list()).toHaveLength(2);
  });

  it('cuts a rule of its own out beside a twin that stays', () => {
    // The 2007 element stays, so its twin stays with it; the rule of
    // its own is named by its place among the rules the sheet shows,
    // which counts neither the twin nor the formats before it.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="iconSet" priority="4">' +
        '<x14:iconSet iconSet="3Stars"/></x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    const cut = table.removeElements([], [], [{ format: 0, rule: 0 }]);
    expect(cut.changed).toBe(true);
    // The rule of its own is the second `<x14:cfRule>`, after the twin.
    expect([...cut.drops]).toEqual([[0, [1]]]);
    // Both 2007 elements stay where they were.
    expect(table.list()).toHaveLength(2);
  });

  it('takes the element whole when the two cuts together empty it', () => {
    // The 2007 element going cuts its twin; naming the rule of its own
    // beside it would leave the element with nothing in it, which Excel
    // does not write — so it goes whole, wrappers weighed and all.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="iconSet" priority="4">' +
        '<x14:iconSet iconSet="3Stars"/></x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    const both = table.removeElements([0], [], [{ format: 0, rule: 0 }]);
    expect(both.changed).toBe(true);
    expect(both.drops.size).toBe(0);
    expect([...both.extensions]).toEqual([[0, []]]);
  });

  it('will not cut a twin out that carries an attribute of its own', () => {
    // The 2007 rule goes, so its twin must be cut; but the twin's own
    // start tag says something this model does not hold, and cutting
    // it would take that away. A rule of its own stands beside it, so
    // the element cannot simply go whole either.
    const own = extLst
      .replace(
        '<xm:sqref>',
        '<x14:cfRule type="iconSet" priority="4">' +
          '<x14:iconSet iconSet="3Stars"/></x14:cfRule><xm:sqref>',
      )
      .replace('id="{1}"/>', 'id="{1}" z:keep="42" xmlns:z="urn:z"/>');
    const table = new ConditionalFormats([named, plain], ns, () => own);
    expect(() => table.removeElements([0])).toThrow(
      /a rule of .* holds elements xcelljs does not model/,
    );
    expect(table.list()).toHaveLength(2);
  });

  it('will not take the element whole over a rule attribute either', () => {
    // The attribute answers for its rule now, not for the element. The
    // whole removal has to add the rules back together, or what one of
    // them carries would go unweighed.
    // No twin in this one, so nothing else can turn the removal down
    // first: the rule's own attribute has to.
    const own = extLst.replace(
      '<x14:cfRule type="dataBar" priority="3" id="{1}"/>',
      '<x14:cfRule type="iconSet" priority="4" z:keep="42" ' +
        'xmlns:z="urn:z"><x14:iconSet iconSet="3Stars"/></x14:cfRule>',
    );
    const table = new ConditionalFormats([plain], ns, () => own);
    expect(() => table.removeElements([], [0])).toThrow(
      /holds elements xcelljs does not model/,
    );
  });

  it('will not cut a rule out that carries an attribute of its own', () => {
    // The attribute is on the `<x14:cfRule>` start tag, so it goes with
    // the rule: cutting it out would lose what the file says. It is the
    // **rule's**, not the element's — the rule's number is worked out
    // before the attribute is weighed.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="iconSet" priority="4" z:keep="42" ' +
        'xmlns:z="urn:z"><x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
        '<xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    expect(() =>
      table.removeElements([], [], [{ format: 0, rule: 0 }]),
    ).toThrow(/a rule of .* holds elements xcelljs does not model/);
  });

  it('cuts the rule beside one that carries an attribute of its own', () => {
    // The same file, the other rule: what the one staying carries is
    // not weighed, because it stays exactly where it was written.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="iconSet" priority="4" z:keep="42" ' +
        'xmlns:z="urn:z"><x14:iconSet iconSet="3Stars"/></x14:cfRule>' +
        '<x14:cfRule type="iconSet" priority="5">' +
        '<x14:iconSet iconSet="3Triangles"/></x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    // The file's own rule is the 2007 element's twin, so it is no rule
    // of this list: the two added ones are 0 and 1 here, and 1 is the
    // third `<x14:cfRule>` of the file.
    const cut = table.removeElements([], [], [{ format: 0, rule: 1 }]);
    expect(cut.changed).toBe(true);
    expect([...cut.drops]).toEqual([[0, [2]]]);
  });

  it('will not cut a rule out whose dxf holds a vocabulary of its own', () => {
    // A `<x14:dxf>` is an ordinary differential format, written in the
    // spreadsheet's own namespace, so what it holds there needs no
    // modelling. Anything else under it is a vocabulary the file
    // brought with it, and cutting the rule would take it away unseen.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="cellIs" operator="greaterThan" priority="4">' +
        '<xm:f>1</xm:f><x14:dxf xmlns:z="urn:z"><z:keep/></x14:dxf>' +
        '</x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    expect(() =>
      table.removeElements([], [], [{ format: 0, rule: 0 }]),
    ).toThrow(/a rule of .* holds elements xcelljs does not model/);
  });

  it('cuts a rule out whose dxf holds an ordinary format', () => {
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="cellIs" operator="greaterThan" priority="4">' +
        `<xm:f>1</xm:f><x14:dxf><font xmlns="${main}"><b/></font>` +
        `<fill xmlns="${main}"><patternFill>` +
        '<bgColor rgb="FFFFFF00"/></patternFill></fill></x14:dxf>' +
        '</x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    expect(table.removeElements([], [], [{ format: 0, rule: 0 }]).changed).toBe(
      true,
    );
  });

  it('will not cut a twin out that holds markup of its own', () => {
    // The 2007 rule goes, so its twin must; but writing the element
    // again without that rule would take what it holds with it.
    const own = extLst
      .replace(
        '<xm:sqref>',
        '<x14:cfRule type="iconSet" priority="4">' +
          '<x14:iconSet iconSet="3Stars"/></x14:cfRule><xm:sqref>',
      )
      .replace('id="{1}"/>', 'id="{1}"><x14:future/></x14:cfRule>');
    const table = new ConditionalFormats([named, plain], ns, () => own);
    expect(() => table.removeElements([0])).toThrow(
      /a rule of .* holds elements xcelljs does not model/,
    );
    expect(table.list()).toHaveLength(2);
  });

  it('leaves an Excel 2010 rule of its own beside the one going', () => {
    // A rule with a number of its own is a rule of its own, named by
    // nothing (MS-XLSX, CT_CfRule) — an icon set Excel 2007 cannot spell,
    // say. Taking the element whole would take it too, so only the twin
    // is cut out.
    const own = extLst.replace(
      '<xm:sqref>',
      '<x14:cfRule type="iconSet" priority="4">' +
        '<x14:iconSet iconSet="3Stars"/></x14:cfRule><xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => own);
    // The element holds a rule of its own, which nothing of 2007 speaks
    // for: the twin is cut out and that one stays where it was.
    const cut = table.removeElements([0]);
    expect(cut.changed).toBe(true);
    // The twin is the first `<x14:cfRule>`; the rule of its own was put
    // in after it, before the cells.
    expect([...cut.drops]).toEqual([[0, [0]]]);
    expect(table.list()).toHaveLength(1);
  });

  it('keeps an Excel 2010 rule it could not write again', () => {
    const noted = extLst.replace(
      '<xm:sqref>A1:A9 E1:E9</xm:sqref>',
      '<xm:sqref>A1:A9 E1:E9<!-- why --></xm:sqref>',
    );
    const table = new ConditionalFormats([named, plain], ns, () => noted);
    expect(() => table.removeElements([0])).toThrow(
      /holds elements xcelljs does not model, which removing it would lose/,
    );
    expect(table.list()).toHaveLength(2);
    // The rule with no Excel 2010 half of its own goes all the same.
    expect(table.removeElements([1]).changed).toBe(true);
  });

  it('finds x14 ranges by namespace, wherever the prefix is declared', () => {
    // Declared on xm:sqref itself, and x14 bound on the part root.
    const own =
      '<extLst><ext><x14:conditionalFormattings><x14:conditionalFormatting>' +
      `<xm:sqref xmlns:xm="${XM}">G1:G9</xm:sqref>` +
      '</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';
    const root = new Spelling(
      '',
      false,
      'r',
      new Map([
        ['', NS_MAIN],
        ['x14', X14],
      ]),
    );
    const table = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="G1:G9"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>',
      ],
      root,
      () => own,
    );
    const { extensions } = table.remove(r('G5'));
    expect(shrinkCfExtensions(own, extensions, root.bindings)).toContain(
      '>G1:G4 G6:G9<',
    );
    // The same names in other namespaces, or outside a conditional format, do not count.
    expect(
      readExtensions(
        `<extLst xmlns:x14="urn:other" xmlns:xm="${XM}"><x14:conditionalFormatting><xm:sqref>A1</xm:sqref></x14:conditionalFormatting>` +
          `<ext xmlns:x14="${X14}"><x14:dataValidation><xm:sqref>B1</xm:sqref></x14:dataValidation>` +
          '<x14:conditionalFormatting><z:sqref xmlns:z="urn:z">C1</z:sqref><xm:sqref>D1</xm:sqref></x14:conditionalFormatting>' +
          `<x14:conditionalFormatting><sqref xmlns="${XM}">E1</sqref></x14:conditionalFormatting></ext></extLst>`,
        new Map(),
      ),
    ).toEqual({ ranges: [r('D1'), r('E1')], priority: 0 });
  });

  it('removes from many elements through an index', () => {
    const start = cpuMillis();
    const table = new ConditionalFormats([], ns, () => undefined);
    const rule: CfRule = { type: 'duplicateValues', priority: 1, formulas: [] };
    for (let row = 1; row <= 20_000; row++)
      table.add([{ top: row, left: 1, bottom: row, right: 3 }], [rule]);
    for (let row = 1; row <= 20_000; row += 2)
      table.remove({ top: row, left: 2, bottom: row, right: 2 });
    expect(table.list()).toHaveLength(20_000);
    // CPU milliseconds (`cpuMillis`). Without the index each removal
    // walks every rule, which is 20,000 × 10,000 comparisons.
    expect(cpuMillis() - start).toBeLessThan(3000);
    // Overlapping elements are all found.
    const overlapping = new ConditionalFormats([], ns, () => undefined);
    overlapping.add([r('A1:B2')], [rule]);
    overlapping.add([r('B2:C3')], [rule]);
    expect(overlapping.remove(r('A1:C3')).changed).toBe(true);
    expect(overlapping.list()).toEqual([]);
  });
});

describe('following row edits', () => {
  const scope = { sheet: 'S', own: true, order: ['S', 'T'] };
  const remove = { axis: 'row', at: 4, count: -2 } as const;
  const insert = { axis: 'row', at: 3, count: 1 } as const;

  it('moves read elements, splitting one whose cells read differently', () => {
    const table = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}" xmlns:c="urn:c" c:uid="{C}"><cfRule type="expression" priority="2"><formula>A5&gt;0</formula></cfRule></conditionalFormatting>',
        '<conditionalFormatting sqref="D1:D9"><cfRule type="colorScale" priority="3"><colorScale><cfvo type="num" val="$A$1"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>',
        '<conditionalFormatting sqref="E4:E5"><cfRule type="top10" priority="1" rank="1"/></conditionalFormatting>',
        '<conditionalFormatting sqref="F1:F9"><cfRule type="iconSet" priority="4"><iconSet><cfvo type="min"/><cfvo type="num" val="$A$9"/><cfvo type="formula" val="$A$2"/></iconSet></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(table.checkShift(remove, scope)).toBeUndefined();
    table.shift(remove, scope);
    expect(table.isModified).toBe(true);
    expect(
      table
        .list()
        .map((e) => [
          e.ranges.join(' '),
          e.rules.map((rule) => [
            rule.priority,
            ...rule.formulas,
            ...((rule.iconSet ?? rule.colorScale)?.thresholds.map(
              (t) => t.value ?? '',
            ) ?? []),
          ]),
        ]),
    ).toEqual([
      // B2 read A5 (deleted); B3 reads A6, now A4; B4 (was B6) A9, now A7.
      ['B2', [[1, '#REF!>0']]],
      ['B3', [[2, 'A4>0']]],
      ['B4', [[3, 'A7>0']]],
      ['D1:D7', [[4, '$A$1', '']]],
      ['F1:F7', [[5, '', '$A$7', '$A$2']]],
    ]);
    const { replaced, added } = table.changes(Scope.of(ns));
    expect(added).toBe('');
    expect(replaced.get(2)).toBe('');
    expect(replaced.get(1)).toBe(
      '<conditionalFormatting sqref="D1:D7"><cfRule type="colorScale" priority="4"><colorScale><cfvo type="num" val="$A$1"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>',
    );
    expect(replaced.get(3)).toBe(
      '<conditionalFormatting sqref="F1:F7"><cfRule type="iconSet" priority="5"><iconSet><cfvo type="min"/><cfvo type="num" val="$A$7"/><cfvo type="formula" val="$A$2"/></iconSet></cfRule></conditionalFormatting>',
    );
    // The copies follow the original in its place, without its revision id
    // (a uid of another namespace stays).
    expect(replaced.get(0)).toBe(
      '<conditionalFormatting sqref="B2" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}" xmlns:c="urn:c" c:uid="{C}"><cfRule type="expression" priority="1"><formula>#REF!&gt;0</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="B3" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="{C}"><cfRule type="expression" priority="2"><formula>A4&gt;0</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="B4" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:c" c:uid="{C}"><cfRule type="expression" priority="3"><formula>A7&gt;0</formula></cfRule></conditionalFormatting>',
    );
    expect(table.takePriority()).toBe(6);
    // Shrunk later, a moved element keeps its new formulas.
    expect(table.remove(r('D7')).changed).toBe(true);
    expect(table.changes(Scope.of(ns)).replaced.get(1)).toContain(
      'sqref="D1:D6"><cfRule type="colorScale" priority="4">',
    );
  });

  it('splits several rules together, and keeps the markup in their formulas', () => {
    // Every rule of an element goes into every piece, which is cut
    // wherever any of them comes to read something else (Excel 16.115,
    // 2026-11-20).
    const several = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="1"><formula>A5&gt;0</formula></cfRule><cfRule type="expression" priority="2"><formula>A6&gt;0</formula></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(several.checkShift(remove, scope)).toBeUndefined();
    several.shift(remove, scope);
    expect(several.changes(Scope.of(ns)).replaced.get(0)).toBe(
      '<conditionalFormatting sqref="B2"><cfRule type="expression" priority="1"><formula>#REF!&gt;0</formula></cfRule><cfRule type="expression" priority="4"><formula>A4&gt;0</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="B3"><cfRule type="expression" priority="2"><formula>A4&gt;0</formula></cfRule><cfRule type="expression" priority="5"><formula>A5&gt;0</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="B4"><cfRule type="expression" priority="3"><formula>A7&gt;0</formula></cfRule><cfRule type="expression" priority="6"><formula>A8&gt;0</formula></cfRule></conditionalFormatting>',
    );
    // Moving whole, they are fine.
    expect(
      new ConditionalFormats(
        [
          '<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="1"><formula>A5&gt;0</formula></cfRule><cfRule type="expression" priority="2"><formula>TRUE</formula></cfRule></conditionalFormatting>',
        ],
        ns,
        () => undefined,
      ).checkShift({ axis: 'row', at: 1, count: 1 }, scope),
    ).toBeUndefined();
    // A comment inside a formula is no element of the format, so it is
    // the formula check that catches it — for every piece, since a
    // formula the first piece leaves alone may be rewritten in a later.
    const noted = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6">' +
          '<cfRule type="expression" priority="1"><formula>A8&gt;0</formula></cfRule>' +
          '<cfRule type="expression" priority="2"><formula>A9<!-- why -->&gt;0</formula></cfRule>' +
          '</conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(noted.checkShift({ axis: 'row', at: 10, count: 1 }, scope)).toMatch(
      /holds elements xcelljs does not model, which rewriting it would lose/,
    );
    // Nothing of it rewritten, the comment is no obstacle.
    expect(
      noted.checkShift({ axis: 'row', at: 30, count: 1 }, scope),
    ).toBeUndefined();
    // Nor is it when the edit rewrites the other rule's formula only:
    // the one holding it reads an absolute cell and is left alone.
    const fixed = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6">' +
          '<cfRule type="expression" priority="1"><formula>A8&gt;0</formula></cfRule>' +
          '<cfRule type="expression" priority="2"><formula>$A$9<!-- why -->&gt;0</formula></cfRule>' +
          '</conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(
      fixed.checkShift({ axis: 'row', at: 10, count: 1 }, scope),
    ).toBeUndefined();
    // A copy reads from where it lands, so one rewriting that formula
    // would lose what is written inside it; one that does not is fine.
    expect(noted.checkCopy(r('A2:Z2'), 23, 0)).toMatch(
      /a formula of the conditional format over B2:B6 holds elements xcelljs does not model, which copying it would lose/,
    );
    expect(fixed.checkCopy(r('A2:Z2'), 23, 0)).toBeUndefined();
    // Markup inside a formula is markup the element holds, so a split
    // that would copy it is refused before the rules are counted.
    const held = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="1"><formula>A8<z:c xmlns:z="urn:z"/>&gt;0</formula></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(held.checkShift({ axis: 'row', at: 10, count: 1 }, scope)).toMatch(
      /holds elements xcelljs does not model, which would be copied/,
    );
  });

  it('splits a rule judging the whole range, as Excel splits one', () => {
    // A rank, an average or a scale judges each cell against the range
    // it is on, so the pieces judge apart — which is what Excel does
    // with them (Excel 16.115, 2026-11-20).
    const icons = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6"><cfRule type="iconSet" priority="1"><iconSet><cfvo type="min"/><cfvo type="formula" val="A8"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    const edge = { axis: 'row', at: 10, count: 1 } as const;
    expect(icons.checkShift(edge, scope)).toBeUndefined();
    icons.shift(edge, scope);
    expect(icons.changes(Scope.of(ns)).replaced.get(0)).toBe(
      '<conditionalFormatting sqref="B2:B3"><cfRule type="iconSet" priority="1"><iconSet><cfvo type="min"/><cfvo type="formula" val="A8"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="B4:B6"><cfRule type="iconSet" priority="2"><iconSet><cfvo type="min"/><cfvo type="formula" val="A11"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>',
    );
    // One with nothing to read of its own rides along with a rule that
    // splits, and is in both pieces.
    const ranked = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="1"><formula>A8&gt;0</formula></cfRule><cfRule type="top10" priority="2" rank="3"/></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    expect(ranked.checkShift(edge, scope)).toBeUndefined();
    ranked.shift(edge, scope);
    const pieces = ranked.changes(Scope.of(ns)).replaced.get(0)!;
    expect(
      [...pieces.matchAll(/sqref="([^"]*)"/g)].map((one) => one[1]),
    ).toEqual(['B2:B3', 'B4:B6']);
    expect([...pieces.matchAll(/type="top10"/g)]).toHaveLength(2);
  });

  it('moves elements added in memory, and leaves others alone', () => {
    const table = new ConditionalFormats([], ns, () => undefined);
    table.add(
      [r('C2:C6')],
      [{ type: 'expression', priority: 1, formulas: ['A5>0'] }],
    );
    table.add(
      [r('F1:F2')],
      [
        {
          type: 'dataBar',
          priority: 2,
          formulas: [],
          dataBar: {
            thresholds: [{ type: 'num', value: '$A$9' }, { type: 'max' }],
          },
        },
      ],
    );
    table.shift(remove, scope);
    const { added } = table.changes(Scope.of(ns));
    expect(added).toContain(
      '<conditionalFormatting sqref="C2"><cfRule type="expression" priority="1"><formula>#REF!&gt;0</formula>',
    );
    expect(added).toContain(
      '<conditionalFormatting sqref="C3"><cfRule type="expression" priority="2"><formula>A4&gt;0</formula>',
    );
    expect(added).toContain(
      '<conditionalFormatting sqref="F1:F2"><cfRule type="dataBar" priority="4"><dataBar><cfvo type="num" val="$A$7"/>',
    );
    const still = new ConditionalFormats([SCALE], ns, () => undefined);
    still.shift({ axis: 'row', at: 20, count: 1 }, scope);
    expect(still.isModified).toBe(false);
    // Removed elements are skipped.
    const gone = new ConditionalFormats([SCALE], ns, () => undefined);
    gone.remove(r('B2:D4'));
    expect(gone.checkShift(insert, scope)).toBeUndefined();
    gone.shift(insert, scope);
    expect(gone.list()).toEqual([]);
  });

  it('numbers equal priorities again in file order', () => {
    const table = new ConditionalFormats(
      [
        '<conditionalFormatting sqref="A2:A6"><cfRule type="expression" priority="1"><formula>A5</formula></cfRule></conditionalFormatting>',
        '<conditionalFormatting sqref="C1"><cfRule type="top10" priority="1"/></conditionalFormatting>',
        '<conditionalFormatting sqref="D2:D6"><cfRule type="expression" priority="1"><formula>D5</formula></cfRule></conditionalFormatting>',
      ],
      ns,
      () => undefined,
    );
    table.shift(remove, scope);
    expect(
      table.list().map((e) => `${e.ranges.join(' ')}:${e.rules[0]!.priority}`),
    ).toEqual(['A2:1', 'A3:4', 'A4:6', 'C1:2', 'D2:3', 'D3:5', 'D4:7']);
  });

  it('refuses what it cannot move', () => {
    // A rule with an Excel 2010 twin (x14) moves; one that would split
    // does not, as the pieces would each need a twin of their own.
    const bar = (cfvo: string) =>
      `<conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="num" val="${cfvo}"/><color rgb="FF638EC6"/></dataBar>` +
      '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>';
    expect(
      new ConditionalFormats([bar('$A$1')], ns, () => undefined).checkShift(
        insert,
        scope,
      ),
    ).toBeUndefined();
    expect(
      new ConditionalFormats([bar('A20')], ns, () => undefined).checkShift(
        { axis: 'row', at: 25, count: 1 },
        scope,
      ),
    ).toMatch(/over A1:A9 would split/);
    // A rule with no twin of its own splits no more freely: the sheet's
    // Excel 2010 rules share the numbering a split writes again.
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const elsewhere =
      `<extLst><ext xmlns:x14="${X14}"><x14:conditionalFormattings>` +
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="dataBar" priority="3" id="{9}"/>' +
      '<xm:sqref>Z1</xm:sqref></x14:conditionalFormatting>' +
      '</x14:conditionalFormattings></ext></extLst>';
    expect(
      new ConditionalFormats(
        [
          '<conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1">' +
            '<dataBar><cfvo type="min"/><cfvo type="num" val="A20"/></dataBar>' +
            '</cfRule></conditionalFormatting>',
        ],
        ns,
        () => elsewhere,
      ).checkShift({ axis: 'row', at: 25, count: 1 }, scope),
    ).toMatch(/over A1:A9 would split/);
    expect(
      new ConditionalFormats(
        [
          '<conditionalFormatting sqref="A1 B:B"><cfRule type="top10" priority="1"/></conditionalFormatting>',
        ],
        ns,
        () => undefined,
      ).checkShift(insert, scope),
    ).toMatch(/ranges of a conditional format \(A1 B:B\) cannot be read/);
    const span = new ConditionalFormats([], ns, () => undefined);
    span.add(
      [r('A1')],
      [{ type: 'expression', priority: 1, formulas: ['SUM(S:T!A1)'] }],
    );
    expect(span.checkShift(insert, scope)).toMatch(/across sheets/);
  });
});
