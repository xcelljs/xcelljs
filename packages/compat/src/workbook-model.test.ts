import { describe, expect, it } from 'vitest';

import { Workbook } from './workbook';

/** The keys ExcelJS's own `wb.model` builds, in its order (4.4.0). */
const KEYS = [
  'creator',
  'lastModifiedBy',
  'lastPrinted',
  'created',
  'modified',
  'properties',
  'worksheets',
  'sheets',
  'definedNames',
  'views',
  'company',
  'manager',
  'title',
  'subject',
  'keywords',
  'category',
  'description',
  'language',
  'revision',
  'contentStatus',
  'themes',
  'media',
  'calcProperties',
];

describe('what a workbook says it holds', () => {
  it('says it in ExcelJS’s own words and order', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const model = wb.model;
    expect(Object.keys(model)).toEqual(KEYS);
    // What ExcelJS answers for a workbook nobody has told anything
    // (4.4.0 measured, 2026-12-08): `Unknown` where nobody said who,
    // the empty text its constructor fills in, and no theme.
    expect({
      creator: model.creator,
      lastModifiedBy: model.lastModifiedBy,
      company: model.company,
      title: model.title,
      language: model.language,
      revision: model.revision,
      contentStatus: model.contentStatus,
      themes: model.themes,
      definedNames: model.definedNames,
      media: model.media,
    }).toEqual({
      creator: 'Unknown',
      lastModifiedBy: 'Unknown',
      company: '',
      title: '',
      language: undefined,
      revision: undefined,
      contentStatus: undefined,
      themes: undefined,
      definedNames: [],
      media: [],
    });
    expect(model.created).toBeInstanceOf(Date);
    expect(model.lastPrinted).toBeUndefined();
    expect(model.properties).toEqual({ date1904: false });
    expect(model.calcProperties).toEqual({ fullCalcOnLoad: false });
  });

  it('says Unknown for a name that is there but empty', () => {
    const wb = new Workbook();
    wb.creator = '';
    wb.lastModifiedBy = '';
    // `this.creator || 'Unknown'` is ExcelJS's own expression, so empty
    // text answers the same as nothing at all.
    expect([wb.model.creator, wb.model.lastModifiedBy]).toEqual([
      'Unknown',
      'Unknown',
    ]);
  });

  it('carries what the workbook was told', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    wb.creator = 'Me';
    wb.title = 'T';
    wb.language = 'ko';
    wb.revision = 7;
    wb.contentStatus = 'Draft';
    wb.properties.date1904 = true;
    wb.calcProperties.fullCalcOnLoad = true;
    wb.definedNames.add('S!A1', 'spot');
    const model = wb.model;
    expect({
      creator: model.creator,
      title: model.title,
      language: model.language,
      revision: model.revision,
      contentStatus: model.contentStatus,
      properties: model.properties,
      calcProperties: model.calcProperties,
      definedNames: model.definedNames,
    }).toEqual({
      creator: 'Me',
      title: 'T',
      language: 'ko',
      revision: 7,
      contentStatus: 'Draft',
      properties: { date1904: true },
      calcProperties: { fullCalcOnLoad: true },
      definedNames: [{ name: 'spot', ranges: ['S!$A$1'] }],
    });
  });

  it('reads its sheets where they are read, and twice over', () => {
    const wb = new Workbook();
    wb.addWorksheet('One').getCell('A1').value = 1;
    wb.addWorksheet('Two').getCell('A1').value = 2;
    const model = wb.model;
    const of = Object.getOwnPropertyDescriptor(model, 'worksheets')!;
    expect([of.get !== undefined, of.enumerable]).toEqual([true, true]);
    expect(model.worksheets.map((sheet) => sheet.name)).toEqual(['One', 'Two']);
    // Each list is built once and kept, and the two are built apart —
    // ExcelJS builds `worksheets` and `sheets` in two passes, so a
    // sheet model in one is not the one in the other (4.4.0 measured,
    // 2026-12-08).
    expect(model.worksheets).toBe(model.worksheets);
    expect(model.sheets[0]).not.toBe(model.worksheets[0]);
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['One', 'Two']);
  });

  it('is a reading of the two settings, not a way into them', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const model = wb.model;
    // ExcelJS hands over the very objects it keeps, so writing to them
    // reaches the workbook; here they are frozen readings, and a write
    // that would go nowhere says so instead (4.4.0 measured,
    // 2026-12-08).
    expect(() => {
      (model.properties as { date1904: boolean }).date1904 = true;
    }).toThrow(TypeError);
    expect(() => {
      (model.calcProperties as { fullCalcOnLoad: boolean }).fullCalcOnLoad =
        true;
    }).toThrow(TypeError);
    expect([wb.properties.date1904, wb.calcProperties.fullCalcOnLoad]).toEqual([
      false,
      false,
    ]);
  });

  it('is a fresh reading every time, and not one to take back', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    expect(wb.model).not.toBe(wb.model);
    expect(() => {
      const model = wb.model;
      wb.model = model;
    }).toThrow(/cannot take a whole workbook’s model/);
  });
  it('says in its type which fields are only read', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const model = wb.model;
    // The casts above are what it takes to try these writes at all:
    // without one TypeScript refuses them, so a caller is told where
    // they are compiled rather than where they run.
    // @ts-expect-error `properties` is a reading, not a field to write.
    model.properties = { date1904: true };
    // @ts-expect-error so is `calcProperties`.
    model.calcProperties = { fullCalcOnLoad: true };
    expect(() => {
      // @ts-expect-error and the theme the file carries.
      model.themes = {};
    }).toThrow(TypeError);
    expect(() => {
      // @ts-expect-error and the pictures it holds.
      model.media = [];
    }).toThrow(TypeError);
    expect([wb.properties.date1904, wb.calcProperties.fullCalcOnLoad]).toEqual([
      false,
      false,
    ]);
  });
});
