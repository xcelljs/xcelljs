import { Workbook as CoreWorkbook } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { SheetProperties, applyProperties } from './sheet-properties';

function bucket(): {
  sheet: ReturnType<CoreWorkbook['addSheet']>;
  properties: SheetProperties;
} {
  const sheet = new CoreWorkbook().addSheet('S');
  return { sheet, properties: new SheetProperties(sheet) };
}

describe('SheetProperties', () => {
  it('answers what a new sheet says, the way ExcelJS does', () => {
    const { properties } = bucket();
    expect({ ...properties }).toEqual({
      tabColor: undefined,
      outlineLevelCol: 0,
      outlineLevelRow: 0,
      defaultRowHeight: 15,
      defaultColWidth: undefined,
      outlineProperties: { summaryBelow: true, summaryRight: true },
    });
  });

  it('holds the sheet, not a copy of it', () => {
    const { sheet, properties } = bucket();
    properties.tabColor = { argb: 'FF00FF00' };
    expect(sheet.tabColor).toEqual({ rgb: 'FF00FF00' });
    sheet.tabColor = { theme: 4, tint: 0.5 };
    expect(properties.tabColor).toEqual({ theme: 4, tint: 0.5 });
    properties.tabColor = undefined;
    expect(sheet.tabColor).toBeUndefined();
  });

  it('writes every name through to the sheet', () => {
    const { sheet, properties } = bucket();
    properties.outlineLevelCol = 2;
    properties.outlineLevelRow = 1;
    properties.defaultRowHeight = 20;
    properties.defaultColWidth = 12;
    properties.outlineProperties = { summaryBelow: false };
    expect(sheet.columnOutlineLevel).toBe(2);
    expect(sheet.rowOutlineLevel).toBe(1);
    expect(sheet.defaultRowHeight).toBe(20);
    expect(sheet.defaultColumnWidth).toBe(12);
    expect(sheet.summaryRowsBelow).toBe(false);
    // The side the object does not name is Excel's own default, as it is
    // for the `<outlinePr>` ExcelJS writes from the same object.
    expect(sheet.summaryColumnsRight).toBe(true);
    properties.defaultColWidth = undefined;
    expect(sheet.defaultColumnWidth).toBeUndefined();
    properties.outlineProperties = undefined;
    expect(sheet.summaryRowsBelow).toBe(true);
    expect(sheet.summaryColumnsRight).toBe(true);
  });

  it('hands out the same two objects, so changing one reaches the sheet', () => {
    const { sheet, properties } = bucket();
    properties.tabColor = { argb: 'FF00FF00' };
    properties.tabColor!.argb = 'FFFF0000';
    properties.tabColor!.tint = 0.5;
    expect(sheet.tabColor).toEqual({ rgb: 'FFFF0000', tint: 0.5 });
    properties.outlineProperties!.summaryBelow = false;
    expect(sheet.summaryRowsBelow).toBe(false);
    expect(sheet.summaryColumnsRight).toBe(true);
    // Reading one twice gives the same object, as ExcelJS's plain one does.
    expect(properties.outlineProperties).toBe(properties.outlineProperties);
    expect(properties.tabColor).toBe(properties.tabColor);
    // Both still read the sheet, not a copy taken when they were made.
    sheet.tabColor = { theme: 2 };
    expect(properties.tabColor).toEqual({ theme: 2 });
    // And a sheet with no tab colour has none, not an empty object.
    sheet.tabColor = undefined;
    expect(properties.tabColor).toBeUndefined();
  });

  it('lists the parts of a tab colour that are there, as ExcelJS does', () => {
    const { properties } = bucket();
    properties.tabColor = { argb: 'FFFF0000' };
    expect(Object.keys(properties.tabColor!)).toEqual(['argb']);
    properties.tabColor!.tint = 0.5;
    expect(Object.keys(properties.tabColor!)).toEqual(['argb', 'tint']);
  });

  it('counts a change made through one of them as having been told', () => {
    const { properties } = bucket();
    properties.outlineProperties!.summaryRight = false;
    expect([...properties.assigned]).toEqual(['outlineProperties']);
  });

  it('leaves both summary sides alone when one of them is no good', () => {
    const { sheet, properties } = bucket();
    expect(() => {
      properties.outlineProperties = {
        summaryBelow: false,
        summaryRight: 'bad' as unknown as boolean,
      };
    }).toThrow(/summary positions/);
    expect(sheet.summaryRowsBelow).toBe(true);
    expect(sheet.summaryColumnsRight).toBe(true);
  });

  it('takes null for a tab colour, as the other compat setters do', () => {
    const { sheet, properties } = bucket();
    properties.tabColor = { argb: 'FFFF0000' };
    (properties as { tabColor?: unknown }).tabColor = null;
    expect(sheet.tabColor).toBeUndefined();
  });

  it('carries dyDescent, which the file keeps beside the row height', () => {
    const { properties } = bucket();
    expect(properties.dyDescent).toBeUndefined();
    properties.dyDescent = 0.25;
    expect(properties.dyDescent).toBe(0.25);
    expect(Object.keys({ ...properties })).toContain('dyDescent');
    properties.dyDescent = undefined;
    expect(properties.dyDescent).toBeUndefined();
  });

  it('refuses a height the file could not carry', () => {
    const { properties } = bucket();
    expect(() => {
      properties.defaultRowHeight = undefined;
    }).toThrow(/needs a defaultRowHeight/);
  });

  it('remembers which names it was told', () => {
    const { properties } = bucket();
    expect([...properties.assigned]).toEqual([]);
    properties.outlineLevelCol = 1;
    properties.tabColor = { argb: 'FFFF0000' };
    expect([...properties.assigned]).toEqual(['outlineLevelCol', 'tabColor']);
  });
});

describe('applyProperties', () => {
  it('applies the names it is given, in the bucket’s own order', () => {
    const { sheet, properties } = bucket();
    applyProperties(properties, {
      outlineLevelRow: 3,
      tabColor: { argb: 'FFFF0000' },
      defaultColWidth: undefined,
    });
    expect(sheet.rowOutlineLevel).toBe(3);
    expect(sheet.tabColor).toEqual({ rgb: 'FFFF0000' });
    expect([...properties.assigned]).toEqual(['tabColor', 'outlineLevelRow']);
  });

  it('puts back what it had already set when a later name is no good', () => {
    const { sheet, properties } = bucket();
    expect(() =>
      applyProperties(properties, {
        tabColor: { argb: 'FF00FF00' },
        defaultColWidth: 12,
        outlineProperties: { summaryBelow: false },
        defaultRowHeight: -1,
      }),
    ).toThrow(/default row height/);
    expect(sheet.tabColor).toBeUndefined();
    expect(sheet.defaultColumnWidth).toBeUndefined();
    expect(sheet.summaryRowsBelow).toBe(true);
    expect(sheet.defaultRowHeight).toBe(15);
  });

  it('puts back the colour the sheet already had', () => {
    const { sheet, properties } = bucket();
    properties.tabColor = { argb: 'FF00FF00', tint: 0.5 };
    expect(() =>
      applyProperties(properties, {
        tabColor: { theme: 2 },
        defaultRowHeight: -1,
      }),
    ).toThrow(/default row height/);
    expect(sheet.tabColor).toEqual({ rgb: 'FF00FF00', tint: 0.5 });
  });

  it('names what it does not carry', () => {
    const { properties } = bucket();
    expect(() =>
      applyProperties(properties, { nope: 1, other: 2 } as never),
    ).toThrow(/`nope`, `other`/);
  });
});
