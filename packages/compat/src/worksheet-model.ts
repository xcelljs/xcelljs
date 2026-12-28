import type { DeepReadonly } from './frozen';
import type { CompatRowModel } from './row-model';
import type { CompatStyle } from './style';
import type { Worksheet } from './worksheet';

import { alike } from './cell-model';
import { deepFreeze, lazy } from './frozen';
import { Range } from './range';

/** The picture behind the cells, as ExcelJS lists it among the media. */
export interface CompatBackgroundModel {
  type: 'background';
  imageId: number;
}

/** A sheet's media: its pictures, and the one behind the cells. */
export type CompatMediaModel =
  | ReturnType<Worksheet['getImages']>[number]
  | DeepReadonly<CompatBackgroundModel>;

/**
 * One `<col>` range as ExcelJS reads it (`Column.toModel`): the columns
 * from {@link min} to {@link max} that would be drawn alike, as one
 * entry. Columns carrying nothing of their own are left out.
 */
export interface CompatColumnModel {
  min: number;
  max: number;
  /**
   * The width the columns carry. ExcelJS writes its default (9) where a
   * column has none; compat says it has none, as `column.width` does.
   */
  width: number | undefined;
  style: CompatStyle;
  isCustomWidth: boolean;
  hidden: boolean;
  outlineLevel: number;
  collapsed: boolean;
}

/**
 * A sheet as ExcelJS reads one (`ws.model`): everything it holds, in the
 * order ExcelJS builds it. Each part is what the sheet's own property
 * answers, so a handle stays a handle and a frozen copy stays frozen.
 */
export interface CompatWorksheetModel {
  id: number;
  name: string;
  dataValidations: Worksheet['dataValidations']['model'];
  properties: Worksheet['properties'];
  state: Worksheet['state'];
  pageSetup: Worksheet['pageSetup'];
  headerFooter: Worksheet['headerFooter'];
  rowBreaks: Worksheet['rowBreaks'];
  views: Worksheet['views'];
  autoFilter: Worksheet['autoFilter'];
  media: CompatMediaModel[];
  sheetProtection: Worksheet['sheetProtection'];
  tables: ReturnType<Worksheet['getTables']>[number]['model'][];
  conditionalFormattings: Worksheet['conditionalFormattings'];
  cols: CompatColumnModel[] | undefined;
  rows: CompatRowModel[];
  dimensions: Range;
  merges: string[];
}

/** The sheet's model, as ExcelJS builds one: a fresh object each time. */
export function modelOfSheet(sheet: Worksheet): CompatWorksheetModel {
  const rows: CompatRowModel[] = [];
  const dimensions = new Range();
  // Only the rows that could have one are asked: the sheet's own and
  // the ones a merge reaches. ExcelJS walks its row array, which holds
  // nothing for the empty stretches either.
  for (const number of sheet.modelRows()) {
    const model = sheet.rowAt(number).model;
    if (model === null) continue;
    // ExcelJS measures the sheet by the rows' own ends rather than by
    // the stored dimension, so a row holding nothing moves nothing.
    dimensions.expand(model.number, model.min, model.number, model.max);
    rows.push(model);
  }
  const background = sheet.getBackgroundImageId();
  const model: Record<string, unknown> = {
    id: sheet.id,
    name: sheet.name,
  };
  // The rules are laid out cell by cell, which a sheet-wide rule makes
  // too long to write down; that is this part's own answer to give, so
  // it is read where it is read and does not take the rest with it.
  // Laying them out again for each read would be the same cost over
  // again, so the first read is the one the model keeps — a refusal is
  // not kept, since nothing was laid out.
  let rules: ReturnType<typeof sheet.dataValidations.model.valueOf> | undefined;
  lazy(model, 'dataValidations', () => (rules ??= sheet.dataValidations.model));
  Object.assign(model, {
    properties: sheet.properties,
    state: sheet.state,
    pageSetup: sheet.pageSetup,
    headerFooter: sheet.headerFooter,
    rowBreaks: sheet.rowBreaks,
    views: sheet.views,
    autoFilter: sheet.autoFilter,
    media: [
      ...sheet.getImages(),
      ...(background === undefined
        ? []
        : [deepFreeze({ type: 'background' as const, imageId: background })]),
    ],
    sheetProtection: sheet.sheetProtection,
    tables: sheet.getTables().map((table) => table.model),
    conditionalFormattings: sheet.conditionalFormattings,
    cols: colsOfSheet(sheet),
    rows,
    dimensions,
    merges: sheet.mergeRanges(),
  });
  return model as unknown as CompatWorksheetModel;
}

/**
 * The sheet's columns as ExcelJS lists them (`Column.toModel`): columns
 * carrying nothing of their own are left out, and the ones beside each
 * other that would be drawn alike are one entry.
 */
export function colsOfSheet(sheet: Worksheet): CompatColumnModel[] | undefined {
  const cols: CompatColumnModel[] = [];
  let open: CompatColumnModel | undefined;
  sheet.columns.forEach((column, index) => {
    if (column.isDefault) {
      open = undefined;
      return;
    }
    if (open !== undefined && drawnAlike(column, open)) {
      open.max = index + 1;
      return;
    }
    open = {
      min: index + 1,
      max: index + 1,
      width: column.width,
      style: column.style,
      isCustomWidth: column.isCustomWidth,
      hidden: column.hidden,
      outlineLevel: column.outlineLevel,
      collapsed: column.collapsed,
    };
    cols.push(open);
  });
  return cols.length > 0 ? cols : undefined;
}

/** Whether a column would be drawn as the entry beside it is. */
function drawnAlike(
  column: Worksheet['columns'][number],
  entry: CompatColumnModel,
): boolean {
  return (
    column.width === entry.width &&
    column.hidden === entry.hidden &&
    column.outlineLevel === entry.outlineLevel &&
    alike(column.style, entry.style)
  );
}
