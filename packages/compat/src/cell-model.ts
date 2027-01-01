import type { Cell } from './cell';
import type { CompatComment, CompatNote } from './note';
import type { CompatStyle } from './style';
import type {
  CompatCellValue,
  CompatHyperlinkValue,
  CompatResult,
  CompatRichTextValue,
} from './value';
import type { ValueTypeValue } from './value-type';

import { XcellError, parseRange } from '@xcelljs/core';

import { fromComment, toComment } from './note';
import { unwritten } from './value';
import { ValueType } from './value-type';

/**
 * A cell as ExcelJS holds it (`cell.model`): what the cell is, what it
 * holds, its format, and its note. Which of these a cell's model has
 * depends on its `type`, as ExcelJS's value classes do.
 */
export interface CompatCellModel {
  address: string;
  type: ValueTypeValue;
  /** A number, string, date, boolean, error or rich text. */
  value?: CompatCellValue | undefined;
  /** The cell a merge is written on, for a cell it covers. */
  master?: string | undefined;
  text?: string | undefined;
  hyperlink?: string | undefined;
  tooltip?: string | undefined;
  formula?: string | undefined;
  sharedFormula?: string | undefined;
  shareType?: 'array' | 'shared' | undefined;
  ref?: string | undefined;
  result?: CompatResult | undefined;
  style: CompatStyle;
  comment?: CompatComment | undefined;
}

/** The keys a model of each type has, in the order ExcelJS writes them. */
const SHOWN: Readonly<
  Record<ValueTypeValue, readonly (keyof CompatCellModel)[]>
> = {
  [ValueType.Null]: [],
  [ValueType.Merge]: ['master'],
  [ValueType.Number]: ['value'],
  [ValueType.String]: ['value'],
  [ValueType.Date]: ['value'],
  [ValueType.Hyperlink]: ['text', 'hyperlink'],
  [ValueType.Formula]: [
    'shareType',
    'ref',
    'formula',
    'sharedFormula',
    'result',
  ],
  [ValueType.SharedString]: ['value'],
  [ValueType.RichText]: ['value'],
  [ValueType.Boolean]: ['value'],
  [ValueType.Error]: ['value'],
};

/** Every key a model may have, so that writing one always reaches the cell. */
const EVERY: readonly (keyof CompatCellModel)[] = [
  'address',
  'type',
  'value',
  'master',
  'text',
  'hyperlink',
  'tooltip',
  'formula',
  'sharedFormula',
  'shareType',
  'ref',
  'result',
  'style',
  'comment',
];

/**
 * A handle on a cell's model, as ExcelJS hands over the object its value
 * holds: `cell.model.value = 2` reaches the cell, and so does writing
 * its style or its note (4.4.0 measured, 2026-12-07 — there the object
 * is the value's own, and a write into it is written to the file).
 *
 * Which keys show is the cell's **type** now: `Object.keys` and a spread
 * give what ExcelJS's model of that type has, in its order. The rest are
 * there but hidden, so that a write still reaches the cell instead of
 * landing on a plain property nobody reads.
 */
export class CellModelHandle {
  /** @internal */
  constructor(cell: Cell) {
    for (const key of EVERY)
      Object.defineProperty(this, key, {
        get: () => read(cell, key),
        set: (value: unknown) => {
          write(cell, key, value);
        },
        // Which of these count as the model's own is worked out again
        // on every listing, by the proxy in `modelOf`.
        enumerable: false,
        configurable: true,
      });
  }
}

/** The keys a cell's model shows now, in the order ExcelJS writes them. */
function shownOf(cell: Cell): (keyof CompatCellModel)[] {
  return [
    'address',
    'type',
    ...SHOWN[modelTypeOf(cell)].filter((key) => key !== 'tooltip'),
    ...(hyperlinkOf(cell)?.tooltip === undefined ? [] : (['tooltip'] as const)),
    'style',
    ...(cell.note === undefined ? [] : (['comment'] as const)),
  ];
}

/**
 * The type a cell's model says. It is the cell's own, except that a cell
 * a merge covers is the merge: ExcelJS's `cell.type` says so too.
 */
function modelTypeOf(cell: Cell): ValueTypeValue {
  return cell.type;
}

/** The link value a cell holds, where that is what it holds. */
function hyperlinkOf(cell: Cell): CompatHyperlinkValue | undefined {
  const value = cell.value;
  return cell.type === ValueType.Hyperlink
    ? (value as CompatHyperlinkValue)
    : undefined;
}

/** What one key of a cell's model says. */
function read(cell: Cell, key: keyof CompatCellModel): unknown {
  const type = modelTypeOf(cell);
  switch (key) {
    case 'address':
      return cell.address;
    case 'type':
      return type;
    case 'style':
      return cell.style;
    case 'comment': {
      const note = cell.note;
      return note === undefined ? undefined : toComment(note);
    }
    case 'master':
      return type === ValueType.Merge ? cell.master.address : undefined;
    case 'value':
      return type === ValueType.Hyperlink ||
        type === ValueType.Formula ||
        type === ValueType.Merge ||
        type === ValueType.Null
        ? undefined
        : cell.value;
    case 'text':
    case 'hyperlink':
    case 'tooltip':
      return hyperlinkOf(cell)?.[key];
    case 'formula':
      return cell.formula;
    case 'result':
      return type === ValueType.Formula ? cell.result : undefined;
    case 'sharedFormula':
    case 'shareType':
    case 'ref':
      return formulaPart(cell, key);
  }
}

/** One part of the formula value a cell holds, where it holds one. */
function formulaPart(
  cell: Cell,
  key: 'sharedFormula' | 'shareType' | 'ref',
): unknown {
  if (cell.type !== ValueType.Formula) return undefined;
  const value = cell.value as unknown as Record<string, unknown>;
  return value[key];
}

/** Writes one key of a cell's model through to the cell. */
function write(cell: Cell, key: keyof CompatCellModel, given: unknown): void {
  switch (key) {
    case 'address':
      if (!names(cell, given))
        throw new XcellError(
          `a cell’s model cannot be moved: this is ${cell.address}, not ${JSON.stringify(given)}`,
        );
      return;
    case 'type':
      if (given !== modelTypeOf(cell))
        throw new XcellError(
          'a cell’s type follows what it holds: write `value` rather than `type`',
        );
      return;
    case 'style':
      cell.style = given as CompatStyle;
      return;
    case 'comment':
      cell.note =
        given === undefined || given === null ? undefined : fromComment(given);
      return;
    case 'master':
      throw new XcellError(
        'a merge is made with `ws.mergeCells`, not by writing `master`',
      );
    default:
      covered(cell);
      cell.value = valueWith(cell, key, given);
  }
}

/** The whole value a cell holds once one part of its model is changed. */
function valueWith(
  cell: Cell,
  key: keyof CompatCellModel,
  given: unknown,
): CompatCellValue {
  if (key === 'value') return given as CompatCellValue;
  if (key === 'text' || key === 'hyperlink' || key === 'tooltip') {
    const held = hyperlinkOf(cell);
    const link = {
      text: held?.text ?? '',
      hyperlink: held?.hyperlink ?? '',
      ...(held?.tooltip === undefined ? {} : { tooltip: held.tooltip }),
      [key]: given,
    } as CompatHyperlinkValue;
    return link;
  }
  const held =
    cell.type === ValueType.Formula
      ? (cell.value as unknown as Record<string, unknown>)
      : {};
  const want: Record<string, unknown> = { ...held, [key]: given };
  for (const name of Object.keys(want))
    if (want[name] === undefined) delete want[name];
  // A part with no formula around it is no value, and is not to be taken
  // for an object written as its JSON.
  if (!('formula' in want || 'sharedFormula' in want || 'richText' in want))
    throw unwritten(want);
  return want as unknown as CompatCellValue;
}

/** Whether an address names this very cell, however it is spelled. */
function names(cell: Cell, given: unknown): boolean {
  if (given === undefined || given === null) return true;
  if (typeof given !== 'string') return false;
  const range = parseRange(given.replace(/\$/g, ''));
  return (
    range !== undefined &&
    range.top === cell.row &&
    range.left === cell.col &&
    range.top === range.bottom &&
    range.left === range.right
  );
}

/**
 * Notes a row's model has said but not written yet, by cell address —
 * the last word on each cell, since the cells go in one after another
 * and a later one may take an earlier one back.
 */
export type PendingNotes = Map<string, { cell: Cell; note: CompatNote }>;

/**
 * Writes the notes that were held back, less those the cell already
 * says: a note written again would drop the markup the file holds
 * around it, and a model that said one and then took it back asked for
 * nothing.
 */
export function writePendingNotes(notes: PendingNotes): void {
  for (const { cell, note } of notes.values())
    if (!alike(cell.note, note)) cell.note = note;
}

/**
 * Makes `given` the cell's whole model, as assigning ExcelJS's model
 * does: the value it names, the style it names (none meaning the
 * workbook's own), and the note it names — a model with no `comment`
 * leaves the note the cell already has, which is what ExcelJS's setter
 * does (4.4.0 measured, 2026-12-07).
 */
export function writeCellModel(
  cell: Cell,
  given: unknown,
  /**
   * Where to put the note instead of writing it, for a caller that
   * undoes a refused write by putting the cells back: a note does not
   * live in the cell, so putting the cell back does not put the note
   * back, and writing the old one again would drop the markup the file
   * holds around it. A row's model holds its notes this way and writes
   * them once every cell has gone in (see {@link writePendingNotes}).
   */
  notes?: PendingNotes,
): void {
  if (typeof given !== 'object' || given === null)
    throw new XcellError(
      `a cell’s model is an object, not ${JSON.stringify(given)}`,
    );
  const model = given as Partial<CompatCellModel>;
  if (!names(cell, model.address))
    throw new XcellError(
      `this model is ${JSON.stringify(model.address)}’s, not ${cell.address}’s`,
    );
  // What the cell will say once the notes waiting for it are written:
  // a second model for the same cell has to answer to the first one's
  // note, not to the one the cell still shows.
  const waiting = notes?.get(cell.address);
  // Already what the cell says: a model put straight back changes
  // nothing, so a cell a merge covers, or one that only shares another
  // cell's formula, is not refused for being handed its own model.
  if (waiting === undefined && same(cell, model)) return;
  const value = valueOf(cell, model);
  covered(cell);
  const note =
    model.comment === undefined ? undefined : fromComment(model.comment);
  const style = model.style ?? {};
  // Only what the model really changes is written. Writing a format
  // again would take the cell out of the one its merge shares, and
  // writing a note again would drop the markup the file holds around
  // it — neither of which the model asked for.
  const styling = !alike(cell.style, style);
  const heldNote = waiting === undefined ? cell.note : waiting.note;
  const noting = note !== undefined && !alike(heldNote, note);
  // What the sheet will not take at all is turned down here, before a
  // word is written.
  cell.checkModelParts(style, note);
  // Nothing here is put back, because nothing can be put back whole: a
  // note written again drops the markup the file holds around it, and a
  // format written again takes the cell out of the one its merge
  // shares. So the two that cannot be undone are asked first (above)
  // and the one the sheet can still turn down — the value — is written
  // before them. Each is written only if this model really changes it,
  // so a model that asked for neither leaves both exactly as the file
  // holds them.
  cell.value = value;
  if (noting) {
    if (notes) notes.set(cell.address, { cell, note });
    else cell.note = note;
  }
  if (styling) cell.style = style;
}

/** Refuses to write a value onto a cell a merge covers. */
function covered(cell: Cell): void {
  if (cell.master !== cell)
    throw new XcellError(
      `${cell.address} is covered by the merge on ${cell.master.address}, whose value it shows: write that cell’s model instead`,
    );
}

/**
 * Whether a model says exactly what the cell says now. Every key either
 * model shows is compared, and a key that is not there says the same as
 * one holding nothing.
 */
function same(cell: Cell, model: Partial<CompatCellModel>): boolean {
  const held = modelOf(cell) as unknown as Record<string, unknown>;
  const given = model as unknown as Record<string, unknown>;
  const keys = new Set([...Object.keys(held), ...Object.keys(given)]);
  for (const key of keys) if (!alike(held[key], given[key])) return false;
  return true;
}

/** Deep equality, as far as a cell's model goes. */
export function alike(one: unknown, two: unknown): boolean {
  if (one === two) return true;
  // A box that says nothing about its insets reads as `NaN` there, as
  // it does in ExcelJS; a model holding one still says what the cell
  // says.
  if (Number.isNaN(one) && Number.isNaN(two)) return true;
  if (one === undefined || two === undefined || one === null || two === null)
    return false;
  if (one instanceof Date || two instanceof Date)
    return (
      one instanceof Date &&
      two instanceof Date &&
      one.getTime() === two.getTime()
    );
  if (typeof one !== 'object' || typeof two !== 'object') return false;
  const left = one as Record<string, unknown>;
  const right = two as Record<string, unknown>;
  const keys = new Set([...Object.keys(left), ...Object.keys(right)]);
  for (const key of keys) if (!alike(left[key], right[key])) return false;
  return true;
}

/** The value a whole model stands for. */
function valueOf(cell: Cell, model: Partial<CompatCellModel>): CompatCellValue {
  switch (model.type) {
    case ValueType.Null:
      return null;
    case ValueType.Number:
    case ValueType.String:
    case ValueType.Date:
    case ValueType.Boolean:
    case ValueType.Error:
    case ValueType.RichText:
      return model.value as CompatCellValue;
    case ValueType.Hyperlink:
      return {
        text: model.text as string,
        hyperlink: model.hyperlink as string,
        ...(model.tooltip === undefined ? {} : { tooltip: model.tooltip }),
      };
    case ValueType.Formula:
      return formulaOf(model);
    case ValueType.Merge:
      throw new XcellError(
        `cannot write a merge onto ${cell.address}: a merge is made with \`ws.mergeCells\``,
      );
    case ValueType.SharedString:
      throw new XcellError(
        '@xcelljs/compat does not write a shared-string model: it names a place in the file’s own table, not a value',
      );
    default:
      throw new XcellError(
        `a cell’s model has no type ${JSON.stringify(model.type)}`,
      );
  }
}

/** The formula value a formula model stands for. */
function formulaOf(model: Partial<CompatCellModel>): CompatCellValue {
  const tail = {
    ...(model.result === undefined ? {} : { result: model.result }),
  };
  if (model.sharedFormula !== undefined)
    return { sharedFormula: model.sharedFormula, ...tail };
  return {
    formula: model.formula as string,
    ...tail,
    ...(model.shareType === undefined ? {} : { shareType: model.shareType }),
    ...(model.ref === undefined ? {} : { ref: model.ref }),
  };
}

/**
 * A cell's model: a handle on the cell, as ExcelJS's is on its value. It
 * is a proxy so that `delete` reaches the cell too — ExcelJS's model is
 * the value's own object, and taking a key out of it is written
 * (4.4.0 measured, 2026-12-07).
 */
export function modelOf(cell: Cell): CompatCellModel {
  const handle = new CellModelHandle(cell);
  return new Proxy(handle, {
    deleteProperty(_target, key) {
      if (typeof key === 'string') drop(cell, key as keyof CompatCellModel);
      return true;
    },
    // Listed and spread as the cell is **now**: a model kept from
    // before says what the cell says, keys and all, rather than what it
    // said when it was handed over.
    ownKeys: () => shownOf(cell),
    getOwnPropertyDescriptor: (target, key) => {
      const held = Reflect.getOwnPropertyDescriptor(target, key);
      if (held === undefined) return undefined;
      return {
        ...held,
        enumerable: shownOf(cell).includes(key as keyof CompatCellModel),
      };
    },
  }) as unknown as CompatCellModel;
}

/**
 * Takes one key out of a cell's model, as deleting it from ExcelJS's
 * does. Measured there with a save and a reload (4.4.0, 2026-12-07): the
 * cell loses that much of its value, while `style` and `comment` are
 * put back by the getter each time and so survive.
 */
function drop(cell: Cell, key: keyof CompatCellModel): void {
  switch (key) {
    case 'address':
    case 'type':
    case 'master':
      throw new XcellError(
        `a cell’s \`${key}\` is what the cell is, so it cannot be deleted`,
      );
    case 'style':
    case 'comment':
      // ExcelJS's getter writes both again on the next read, so deleting
      // them changes neither the model nor the file.
      return;
    case 'formula': {
      if (cell.type !== ValueType.Formula) return;
      covered(cell);
      // What is left of a formula is its cached result, which is what
      // ExcelJS writes for the same delete.
      cell.value = cell.result ?? null;
      return;
    }
    case 'hyperlink': {
      const held = hyperlinkOf(cell);
      if (held === undefined) return;
      covered(cell);
      // A link the file hangs on a range covers every cell of it, and
      // no one cell can be taken out of it.
      if (!cell.hasOwnHyperlink)
        throw new XcellError(
          `the link on ${cell.address} is written on a range of cells, so it cannot be taken off this one`,
        );
      cell.value = held.text;
      return;
    }
    default:
      // A key the cell's value has no room for is nothing to take out,
      // which is what deleting it from ExcelJS's model comes to.
      if (read(cell, key) === undefined) return;
      covered(cell);
      cell.value = valueWith(cell, key, undefined);
  }
}

/** What a rich-text value looks like, for the model's sake. */
export type { CompatRichTextValue };
