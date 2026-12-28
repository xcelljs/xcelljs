import { Workbook as CoreWorkbook } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import {
  CompatCalcProperties,
  CompatWorkbookProperties,
  DATE_PROPERTIES,
  TEXT_PROPERTIES,
  initialProperties,
} from './properties';

describe('what a workbook says about itself', () => {
  it('starts where ExcelJS starts', () => {
    const now = new Date('2026-11-30T00:00:00Z');
    const held = initialProperties(now);
    // ExcelJS fills the boxes it shows with empty text and stamps the
    // moment the workbook was made; nobody is named (4.4.0 measured).
    expect(held.text).toEqual({
      title: '',
      subject: '',
      keywords: '',
      category: '',
      description: '',
      company: '',
      manager: '',
    });
    expect(held.dates).toEqual({ created: now, modified: now });
    expect(held.text.creator).toBeUndefined();
    expect(held.dates.lastPrinted).toBeUndefined();
    // Every field is one of the two kinds.
    expect([...TEXT_PROPERTIES, ...DATE_PROPERTIES].length).toBe(15);
  });

  it('says which date system the workbook counts in', () => {
    const core = new CoreWorkbook();
    const properties = new CompatWorkbookProperties(() => core);
    expect(properties.date1904).toBe(false);
    properties.date1904 = true;
    expect(core.dateSystem).toBe(1904);
    expect(properties.date1904).toBe(true);
    properties.date1904 = false;
    expect(core.dateSystem).toBe(1900);
  });

  it('says whether Excel recalculates on open', () => {
    const core = new CoreWorkbook();
    const calc = new CompatCalcProperties(() => core);
    expect(calc.fullCalcOnLoad).toBe(false);
    calc.fullCalcOnLoad = true;
    expect(core.fullCalcOnLoad).toBe(true);
    expect(calc.fullCalcOnLoad).toBe(true);
    calc.fullCalcOnLoad = false;
    expect(core.fullCalcOnLoad).toBe(false);
  });
});
