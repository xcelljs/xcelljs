import type { DefinedNameRanges } from './defined-names';
import type { DeepReadonly } from './frozen';
import type { MediaModel } from './image';
import type { BookViewLike } from './view';
import type { Workbook } from './workbook';
import type { CompatWorksheetModel } from './worksheet-model';

import { lazy } from './frozen';

/**
 * A workbook as ExcelJS reads one (`wb.model`): the twenty-three keys
 * its own getter builds, in that order. Each part is what the
 * workbook's own property answers, so what the file says is what the
 * model says.
 */
export interface CompatWorkbookModel {
  /** Who made it; `Unknown` where nobody said, as ExcelJS answers. */
  creator: string;
  /** Who saved it last; `Unknown` where nobody said. */
  lastModifiedBy: string;
  lastPrinted: Date | undefined;
  created: Date | undefined;
  modified: Date | undefined;
  /** Frozen: compat answers with what the core says, not a field to write. */
  readonly properties: { readonly date1904: boolean };
  worksheets: CompatWorksheetModel[];
  /** The same sheets again, built a second time, as ExcelJS builds them. */
  sheets: CompatWorksheetModel[];
  definedNames: DefinedNameRanges[];
  views: DeepReadonly<BookViewLike>[] | undefined;
  company: string | undefined;
  manager: string | undefined;
  title: string | undefined;
  subject: string | undefined;
  keywords: string | undefined;
  category: string | undefined;
  description: string | undefined;
  language: string | undefined;
  revision: number | undefined;
  contentStatus: string | undefined;
  /**
   * The theme parts the file carries, by name (`theme1`), as their XML.
   * Read-only: what the file said, not a field to write.
   */
  readonly themes: Readonly<Record<string, string>> | undefined;
  readonly media: readonly MediaModel[];
  /** Frozen, like `properties`. */
  readonly calcProperties: { readonly fullCalcOnLoad: boolean };
}

/**
 * Everything the workbook holds, in the order ExcelJS builds it. The
 * sheets are read where they are read: a workbook of big sheets costs
 * nothing here until somebody asks for them, and ExcelJS builds the two
 * lists apart, so each is its own set of sheet models.
 */
export function modelOfWorkbook(workbook: Workbook): CompatWorkbookModel {
  const model: Record<string, unknown> = {
    // ExcelJS writes `Unknown` where nobody said, in the model as in
    // the file (`this.creator || 'Unknown'`).
    creator: workbook.creator || 'Unknown',
    lastModifiedBy: workbook.lastModifiedBy || 'Unknown',
    lastPrinted: workbook.lastPrinted,
    created: workbook.created,
    modified: workbook.modified,
    // ExcelJS hands over its own `properties` object here, which can be
    // written through; compat answers with what the core says, frozen.
    properties: Object.freeze({ date1904: workbook.properties.date1904 }),
  };
  // What the model is a reading of, taken now: a workbook that reads
  // another file over this one leaves this model saying what the file
  // it was read from said, whichever key is asked for first (ExcelJS
  // builds every key there and then, so its model says that too —
  // 4.4.0 measured, 2026-12-08).
  const held = workbook.worksheets;
  const names = workbook.definedNamesOf();
  const theme = workbook.themesHeld();
  const pictures = workbook.picturesOf();
  let themes: Record<string, string> | undefined;
  let media: readonly MediaModel[] | undefined;
  let worksheets: CompatWorksheetModel[] | undefined;
  let sheets: CompatWorksheetModel[] | undefined;
  let ranges: DefinedNameRanges[] | undefined;
  const built = (): CompatWorksheetModel[] => held.map((sheet) => sheet.model);
  lazy(model, 'worksheets', () => (worksheets ??= built()));
  lazy(model, 'sheets', () => (sheets ??= built()));
  // A name is held as the cells it covers, which one name over a whole
  // column lays out a quarter of a million of: that is this key's own
  // cost to carry, so it is read where it is read and the rest of the
  // model is not held up by it.
  lazy(model, 'definedNames', () => (ranges ??= names()));
  Object.assign(model, {
    views: workbook.views,
    company: workbook.company,
    manager: workbook.manager,
    title: workbook.title,
    subject: workbook.subject,
    keywords: workbook.keywords,
    category: workbook.category,
    description: workbook.description,
    language: workbook.language,
    revision: workbook.revision,
    contentStatus: workbook.contentStatus,
  });
  // The theme is the file's own XML, read as the file was read. A part
  // whose bytes could not be read says so here rather than keeping the
  // whole model, and the rest of the keys — the same rule the sheet
  // model's validation rules follow.
  lazy(model, 'themes', () => {
    if (theme.failed !== undefined) throw theme.failed;
    return (themes ??= theme.themes);
  });
  // The pictures of that same file, read where they are read: a sheet
  // model names its pictures by the id they have here, and the two must
  // go on saying the same thing after the workbook has moved on.
  lazy(model, 'media', () => (media ??= pictures()));
  Object.assign(model, {
    calcProperties: Object.freeze({
      fullCalcOnLoad: workbook.calcProperties.fullCalcOnLoad,
    }),
  });
  return model as unknown as CompatWorkbookModel;
}
