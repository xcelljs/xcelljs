import type { Workbook as CoreWorkbook } from '@xcelljs/core';

/**
 * What a workbook says about itself, as ExcelJS code reads and writes it:
 * `workbook.creator`, `workbook.created` and the rest sit on the workbook
 * itself, and the file keeps them in `docProps/core.xml` — all but
 * `company` and `manager`, which live in `docProps/app.xml`.
 *
 * ExcelJS stamps a new workbook with the moment it was made and writes
 * "Unknown" for a creator nobody named; compat says the same thing when it
 * is asked, but writes **only what the code set** (apps/docs/migration.md).
 */

/** The text fields, by the name ExcelJS gives them. */
export const TEXT_PROPERTIES = [
  'creator',
  'lastModifiedBy',
  'title',
  'subject',
  'keywords',
  'category',
  'description',
  'language',
  'revision',
  'contentStatus',
  'company',
  'manager',
] as const;

/** The date fields. */
export const DATE_PROPERTIES = ['created', 'modified', 'lastPrinted'] as const;

export type TextProperty = (typeof TEXT_PROPERTIES)[number];
export type DateProperty = (typeof DATE_PROPERTIES)[number];

/**
 * What ExcelJS's own constructor puts there, which a workbook nobody has
 * told anything shows: the empty text of a box nobody filled in, and the
 * moment the workbook was made. `creator`, `lastModifiedBy` and
 * `lastPrinted` are not among them — those read as nothing (measured
 * 4.4.0, 2026-11-30).
 */
export function initialProperties(now: Date): {
  text: Partial<Record<TextProperty, string>>;
  dates: Partial<Record<DateProperty, Date>>;
} {
  return {
    text: {
      title: '',
      subject: '',
      keywords: '',
      category: '',
      description: '',
      company: '',
      manager: '',
    },
    dates: { created: now, modified: now },
  };
}

/** `workbook.properties`, which ExcelJS fills with the date system. */
export class CompatWorkbookProperties {
  /** @internal */
  constructor(private readonly core: () => CoreWorkbook) {}

  get date1904(): boolean {
    return this.core().dateSystem === 1904;
  }

  set date1904(on: boolean) {
    this.core().dateSystem = on ? 1904 : 1900;
  }
}

/** `workbook.calcProperties`, which ExcelJS fills with the one flag. */
export class CompatCalcProperties {
  /** @internal */
  constructor(private readonly core: () => CoreWorkbook) {}

  get fullCalcOnLoad(): boolean {
    return this.core().fullCalcOnLoad;
  }

  set fullCalcOnLoad(on: boolean) {
    this.core().fullCalcOnLoad = on;
  }
}
