/**
 * `ws.model = …`, which ExcelJS code copies a sheet with:
 * `copy.model = { ...ws.model, name: 'copy', mergeCells: ws.model.merges }`.
 */
import type {
  CfRuleLike,
  ConditionalFormattingLike,
} from './conditional-format';
import type { ImageRangeLike } from './image';
import type { CompatRowModel } from './row-model';
import type { TableLike } from './table';
import type { Workbook } from './workbook';
import type { Worksheet } from './worksheet';
import type {
  CompatColumnModel,
  CompatWorksheetModel,
} from './worksheet-model';

import { XcellError, parseRange } from '@xcelljs/core';

import { applyProperties } from './sheet-properties';
import { corner } from './table';
import { ValueType } from './value-type';

/**
 * A sheet's model as one is assigned: any of what `ws.model` gives, a part
 * left out being left as the sheet has it.
 */
export type CompatWorksheetModelInput = {
  [K in Exclude<keyof CompatWorksheetModel, 'tables'>]?:
    CompatWorksheetModel[K] | undefined;
} & {
  /** As `ws.model` gives one, or as `addTable` takes one. */
  tables?: readonly (TableLike | CompatWorksheetModel['tables'][number])[];
  /** The name ExcelJS's setter takes {@link CompatWorksheetModel.merges} by. */
  mergeCells?: readonly string[] | undefined;
};

const KEYS: ReadonlySet<string> = new Set<keyof CompatWorksheetModelInput>([
  'id',
  'name',
  'dataValidations',
  'properties',
  'state',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'views',
  'autoFilter',
  'media',
  'sheetProtection',
  'tables',
  'conditionalFormattings',
  'cols',
  'rows',
  'dimensions',
  'merges',
  'mergeCells',
]);

/** What the writing asks of the workbook the sheet is in. */
export interface ModelHost {
  /** The bytes of a picture `addImage` or a file gave this id. */
  image(id: number): { data: Uint8Array; extension: string };
  /** A workbook of its own, to try the model in. */
  scratch(): Workbook;
}

/**
 * Fills an empty sheet with a model. The whole of it is written in another
 * workbook first, so a part that is refused leaves this sheet as it was.
 */
export function writeSheetModel(
  sheet: Worksheet,
  given: unknown,
  host: ModelHost,
): void {
  if (typeof given !== 'object' || given === null)
    throw new XcellError('a sheet’s model must be an object');
  const model = given as CompatWorksheetModelInput;
  const others = Object.keys(given).filter((key) => !KEYS.has(key));
  if (others.length > 0)
    throw new XcellError(
      `@xcelljs/compat does not support ${others.map((key) => `\`${key}\``).join(', ')} in a sheet’s model; see https://xcelljs.github.io/xcelljs/migration`,
    );
  if (holdsSomething(sheet))
    throw new XcellError(
      `"${sheet.name}" has content already, and @xcelljs/compat takes a model for a new sheet only: add one with \`addWorksheet\`; see https://xcelljs.github.io/xcelljs/migration`,
    );
  checkTableNames(sheet.workbook, model.tables ?? []);

  const scratch = host.scratch();
  scratch.properties.date1904 = sheet.workbook.properties.date1904;
  const ids = new Map<number, number>();
  fill(scratch.addWorksheet('S'), model, (id) => {
    let own = ids.get(id);
    if (own === undefined) {
      const { data, extension } = host.image(id);
      own = scratch.addImage({
        buffer: data,
        extension: extension as 'png',
      });
      ids.set(id, own);
    }
    return own;
  });
  // The one part that answers to the other sheets, and so was not tried.
  if (model.name !== undefined) sheet.name = model.name;
  fill(sheet, model, (id) => id);
}

/** Whether there is anything on a sheet a model would have to clear. */
function holdsSomething(sheet: Worksheet): boolean {
  const { core } = sheet;
  return (
    sheet.modelRows().length > 0 ||
    core.merges.length > 0 ||
    core.tables.length > 0 ||
    core.dataValidations.length > 0 ||
    core.conditionalFormats.length > 0 ||
    core.extendedConditionalFormats.length > 0 ||
    sheet.getImages().length > 0
  );
}

/** Refuses a table whose name the workbook has: two would need a repair. */
function checkTableNames(
  book: Workbook,
  tables: readonly (TableLike | CompatWorksheetModel['tables'][number])[],
): void {
  const taken = new Set(
    [
      ...book.worksheets.flatMap(({ core }) => core.tables.map((t) => t.name)),
      ...book.xcelljs.names.map(({ name }) => name),
    ].map((name) => name.toLowerCase()),
  );
  for (const { name, displayName = name } of tables) {
    const key = String(displayName).toLowerCase();
    if (taken.has(key))
      throw new XcellError(
        `the workbook has a table or a name "${displayName}" already: give the one in the model another \`name\`, and \`displayName\` with it`,
      );
    taken.add(key);
  }
}

/** Writes a model to an empty sheet, all but its name. */
function fill(
  sheet: Worksheet,
  model: CompatWorksheetModelInput,
  imageId: (id: number) => number,
): void {
  if (model.properties) applyProperties(sheet.properties, model.properties);
  if (model.pageSetup) sheet.pageSetup = model.pageSetup;
  if (model.headerFooter) sheet.headerFooter = model.headerFooter;
  if (model.views?.length) sheet.views = model.views;
  for (const col of model.cols ?? []) writeColumns(sheet, col);
  for (const row of model.rows ?? []) writeRow(sheet, row);
  for (const range of model.mergeCells ?? model.merges ?? [])
    sheet.mergeCellsWithoutStyle(range);
  for (const table of model.tables ?? [])
    if ('tableRef' in table) sheet.putTableOver(asTable(sheet, table));
    else sheet.addTable(table as TableLike);
  if (model.autoFilter) sheet.autoFilter = model.autoFilter;
  if (model.dataValidations)
    sheet.dataValidations.model = model.dataValidations;
  for (const one of inRank(model.conditionalFormattings ?? []))
    sheet.addConditionalFormatting(one);
  for (const medium of model.media ?? [])
    if (medium.type === 'background')
      sheet.addBackgroundImage(imageId(medium.imageId));
    else
      sheet.addImage(imageId(medium.imageId), medium.range as ImageRangeLike);
  for (const { id, min, max } of model.rowBreaks ?? [])
    sheet.getRow(id).addPageBreak(min === undefined ? min : min + 1, max + 1);
  if (model.sheetProtection) sheet.sheetProtection = model.sheetProtection;
}

function writeColumns(sheet: Worksheet, model: CompatColumnModel): void {
  for (let at = model.min; at <= model.max; at++) {
    const column = sheet.getColumn(at);
    column.style = model.style;
    column.width = model.width;
    column.hidden = model.hidden;
    column.outlineLevel = model.outlineLevel;
  }
}

/**
 * Writes one row. A cell a merge covers holds its format too, which
 * ExcelJS drops here, and with it the far borders of the block.
 */
function writeRow(sheet: Worksheet, model: CompatRowModel): void {
  sheet.rowAt(model.number).model = model;
  for (const { type, address, style } of model.cells)
    if (type === ValueType.Merge && Object.keys(style).length > 0)
      sheet.getCell(address).style = style;
}

/** A table as it reads, as one to put over the cells it read from. */
function asTable(
  sheet: Worksheet,
  table: CompatWorksheetModel['tables'][number],
): TableLike {
  const { tableRef, columns, style, name, displayName } = table;
  const { headerRow, totalsRow } = table;
  const range = parseRange(tableRef)!;
  const rows =
    range.bottom - range.top + 1 - Number(headerRow) - Number(totalsRow);
  return {
    name,
    displayName,
    ref: corner(tableRef),
    headerRow,
    totalsRow,
    style,
    columns: columns.map((column, at) => {
      const total = sheet.getCell(range.bottom, range.left + at).value;
      return total !== null && typeof total === 'object' && 'result' in total
        ? { ...column, totalsRowResult: total.result }
        : column;
    }),
    rows: Array.from({ length: rows }, () => []),
  } as unknown as TableLike;
}

/**
 * Conditional formatting in the order its rules rank, since each one added
 * ranks after those there: an entry is taken apart where the rules of
 * another come between its own.
 */
function inRank(
  entries: CompatWorksheetModel['conditionalFormattings'],
): ConditionalFormattingLike[] {
  const ranked = entries
    .flatMap((entry) => entry.rules.map((rule) => ({ entry, rule })))
    .sort((a, b) => a.rule.priority - b.rule.priority);
  const runs: { entry: unknown; ref: string; rules: CfRuleLike[] }[] = [];
  for (const { entry, rule } of ranked) {
    const last = runs.at(-1);
    if (last?.entry === entry) last.rules.push(rule as CfRuleLike);
    else runs.push({ entry, ref: entry.ref, rules: [rule as CfRuleLike] });
  }
  return runs.map(({ ref, rules }) => ({ ref, rules }));
}
