import type { CellRange } from '../model/address';
import type { AxisEdit, BlockMove, ShiftScope } from '../model/shift';
import type { Relationship } from '../opc';
import type { OutlineNode } from './outline';
import type { RelationshipIds } from './relationship-ids';
import type { NewElement } from './scope';

import {
  MAX_COLUMNS,
  MAX_ROWS,
  columnName,
  formatRange,
  parseRange,
} from '../model/address';
import {
  type RuleArea,
  axisNoun,
  refusalOf,
  shiftFormula,
  shiftRange,
  shiftRule,
  topLeft,
  wrapFormula,
} from '../model/shift';
import { ERROR_CODES } from '../model/value';
import { WriteError, XcellError } from '../util/errors';
import {
  XML_DECLARATION,
  assertXmlText,
  escapeAttribute,
  escapeText,
} from '../xml';
import { type Edit, splice } from '../xml';
import { getAttribute, isTrue, unsignedIntOf } from './attributes';
import {
  filterElements,
  filterHasExtensions,
  shiftAutoFilter,
} from './filters';
import { textOf } from './fragment';
import { type Located, children, enter, localIn, readMentions } from './names';
import { NS_MAIN, Spelling } from './namespace';
import { outline } from './outline';
import {
  type TextSlot,
  fillSlot,
  offsetRange,
  overlaps,
  slotOf,
} from './ranges';
import { Scope, isRevisionNamespace } from './scope';
import { editTag } from './tag';

export const TABLE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
export const TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

/** How a table is drawn (`<tableStyleInfo>`). */
export interface TableStyle {
  /** A table style name (`TableStyleMedium2`); `undefined` for none. */
  readonly name: string | undefined;
  readonly showFirstColumn: boolean;
  readonly showLastColumn: boolean;
  readonly showRowStripes: boolean;
  readonly showColumnStripes: boolean;
}

/** What a totals row function is called in the file. */
export type TotalsFunction =
  | 'average'
  | 'count'
  | 'countNums'
  | 'custom'
  | 'max'
  | 'min'
  | 'stdDev'
  | 'sum'
  | 'var';

/**
 * The `SUBTOTAL` code Excel writes in the totals cell of each function
 * (measured in Excel 16.115, 2026-11-21: it reads the code back as the
 * column's `totalsRowFunction`). The 1xx codes leave out hidden rows.
 */
export const TOTALS_SUBTOTAL: Readonly<
  Record<Exclude<TotalsFunction, 'custom'>, number>
> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

/** What one column puts in the totals row. */
export interface TableTotal {
  /** Text in the totals cell (`totalsRowLabel`). */
  readonly label?: string;
  readonly function?: TotalsFunction;
  /** The formula of a `custom` function, as the file writes it. */
  readonly formula?: string;
}

/** A table as read from or written to its part. */
export interface TableModel {
  readonly id: number;
  /** The name formulas use (`displayName`). */
  readonly name: string;
  /** The `name` attribute when it differs from `displayName`. */
  readonly nameAttribute?: string;
  /** The whole table: header row, data and totals row. */
  readonly ref: CellRange;
  readonly columns: readonly string[];
  /** What each column puts in the totals row, by column; `undefined` for none. */
  readonly totals?: readonly (TableTotal | undefined)[];
  readonly headerRow: boolean;
  readonly totalsRow: boolean;
  /** Whether the header row shows filter buttons. */
  readonly autoFilter: boolean;
  /**
   * Whether each column shows its own filter button, by column, where the
   * part says otherwise; absent where every column shows one. A table with
   * no `<autoFilter>` shows none whatever this says.
   */
  readonly buttons?: readonly boolean[];
  readonly style: TableStyle | undefined;
}

/** Whether each column of `table` shows a filter button. */
export function filterButtons(table: TableModel): readonly boolean[] {
  return table.columns.map(
    (_, index) => table.autoFilter && (table.buttons?.[index] ?? true),
  );
}

/** A table part a sheet relates to, as found in the package. */
export interface TableSource {
  readonly relationshipId: string;
  readonly partName: string;
  readonly text: string;
}

/** Reads a table part; `undefined` when it is not a table xcelljs can model. */
export function parseTable(text: string): TableModel | undefined {
  let root;
  let ns;
  try {
    root = outline(text, 3); // <totalsRowFormula> sits three deep
    ns = Spelling.fromRoot(root.name, root.attributes);
  } catch {
    return undefined;
  }
  if (!ns.is(root.name, 'table')) return undefined;
  const get = (name: string) => getAttribute(root.attributes, name);
  const ref = parseRange(get('ref') ?? '');
  const name = get('displayName') ?? get('name');
  if (!ref || name === undefined) return undefined;
  const scope = Scope.of(ns).enter(root.attributes);
  let autoFilter = false;
  let buttons: Set<number> | undefined;
  let style: TableStyle | undefined;
  const columns: string[] = [];
  const totals: (TableTotal | undefined)[] = [];
  for (const child of root.children) {
    const inner = scope.enter(child.attributes);
    const local = inner.local(child.name);
    if (local === 'autoFilter') {
      autoFilter = true;
      for (const column of child.children) {
        const buttonScope = inner.enter(column.attributes);
        if (buttonScope.local(column.name) !== 'filterColumn') continue;
        const id = unsignedIntOf(getAttribute(column.attributes, 'colId'));
        if (id === undefined) continue;
        // CT_FilterColumn says a button is drawn unless the column hides
        // it: `hiddenButton` is false and `showButton` true by default.
        const shown =
          !isTrue(getAttribute(column.attributes, 'hiddenButton')) &&
          !isFalse(getAttribute(column.attributes, 'showButton'));
        if (!shown) (buttons ??= new Set()).add(id);
      }
    } else if (local === 'tableColumns') {
      for (const column of child.children) {
        const columnScope = inner.enter(column.attributes);
        if (columnScope.local(column.name) !== 'tableColumn') continue;
        columns.push(getAttribute(column.attributes, 'name') ?? '');
        totals.push(readTotal(text, column, columnScope));
      }
    } else if (local === 'tableStyleInfo') {
      const flag = (name: string) =>
        isTrue(getAttribute(child.attributes, name));
      style = {
        name: getAttribute(child.attributes, 'name'),
        showFirstColumn: flag('showFirstColumn'),
        showLastColumn: flag('showLastColumn'),
        showRowStripes: flag('showRowStripes'),
        showColumnStripes: flag('showColumnStripes'),
      };
    }
  }
  const nameAttribute = get('name');
  return {
    id: Number(get('id')),
    name,
    ...(nameAttribute !== undefined && nameAttribute !== name
      ? { nameAttribute }
      : {}),
    ref,
    columns,
    ...(totals.some((total) => total !== undefined) ? { totals } : {}),
    headerRow: countedRows(get('headerRowCount'), 1) !== 0,
    totalsRow: countedRows(get('totalsRowCount'), 0) > 0,
    autoFilter,
    ...(buttons && columns.some((_, index) => buttons.has(index))
      ? { buttons: columns.map((_, index) => !buttons.has(index)) }
      : {}),
    style,
  };
}

/** Whether an attribute is written as the schema's `false`. */
function isFalse(value: string | undefined): boolean {
  return value === '0' || value === 'false';
}

/**
 * A `headerRowCount` or `totalsRowCount` as a number, or `fallback` where
 * the part leaves it out or spells it in a way Excel does not read.
 *
 * The schema says `xsd:unsignedInt`, whose lexical space would make
 * `" 0 "` and `"+0"` zero as surely as `"0"` is. Excel does not read it
 * that way. Asked what header row it made of each spelling (16.118,
 * macOS, 2026-12-22), it showed the header row — the default, not the
 * zero the text spells — for `" 0 "`, `"  00  "`, `"&#9;0"`, `"+0"`
 * and `"-0"`, and no header row only for the bare digits `"0"` and
 * `"00"`. `totalsRowCount`, whose default is 0, settles what the header
 * spellings cannot: Excel put a totals row in for `"1"` and none in for
 * `" 1 "` or `"+1"`, so those fall back rather than being read as one.
 * A run of digits and nothing else is a count, then, and everything
 * else falls back the way a missing attribute does.
 */
function countedRows(said: string | undefined, fallback: number): number {
  if (said === undefined) return fallback;
  if (!/^\d+$/u.test(said)) return fallback;
  return Number(said);
}

/**
 * What a `<tableColumn>` puts in the totals row: its label, its function
 * and, for a `custom` function, the formula written below it.
 */
function readTotal(
  text: string,
  column: OutlineNode,
  scope: Scope,
): TableTotal | undefined {
  const label = getAttribute(column.attributes, 'totalsRowLabel');
  const name = getAttribute(column.attributes, 'totalsRowFunction');
  const fn =
    name !== undefined && name !== 'none' && isTotalsFunction(name)
      ? name
      : undefined;
  let formula: string | undefined;
  for (const child of column.children)
    if (scope.enter(child.attributes).local(child.name) === 'totalsRowFormula')
      formula = textOf(text, child);
  if (label === undefined && fn === undefined && formula === undefined)
    return undefined;
  return {
    ...(label !== undefined ? { label } : {}),
    ...(fn !== undefined ? { function: fn } : {}),
    ...(formula !== undefined ? { formula } : {}),
  };
}

function isTotalsFunction(name: string): name is TotalsFunction {
  // By its own keys: `in` would take `toString` and the rest of what
  // every object inherits for functions Excel has never heard of.
  return name === 'custom' || Object.hasOwn(TOTALS_SUBTOTAL, name);
}

/**
 * A table formula after a row or column edit. A totals row formula is one cell's and
 * moves like one. A calculated column's formula is the whole data column's,
 * written as its first data row reads it: it moves as a rule over the
 * column (see {@link shiftRule}) and is written again for the new first
 * data row. Refused (throws) when the rows would end up reading it
 * differently, as one formula can no longer say.
 */
function moveFormula(
  table: TableModel,
  formula: Origin['formulas'][number],
  text: string,
  edit: AxisEdit,
  scope: ShiftScope,
): string {
  const { top, bottom, left } = table.ref;
  const first = (row: number) => row + (table.headerRow ? 1 : 0);
  const dataTop = first(top);
  const dataBottom = bottom - (table.totalsRow ? 1 : 0);
  if (!formula.calculated || dataTop > dataBottom)
    return shiftFormula(text, edit, scope);
  const col = left + formula.column;
  const moved = shiftRule(
    {
      ranges: [{ top: dataTop, bottom: dataBottom, left: col, right: col }],
      formulas: [text],
    },
    edit,
    scope,
  );
  // No data row left: the table goes, or the edit is refused.
  if (!moved || moved.length === 0) return text;
  if (moved.length > 1)
    throw new XcellError(
      `the rows of table "${table.name}" would read its column formula differently: ${text}`,
    );
  const [{ ranges, formulas }] = moved as [RuleArea];
  const ref = scope.own ? shiftRange(table.ref, edit)! : table.ref;
  const from = topLeft(ranges).row;
  return wrapFormula(formulas[0]!, first(ref.top) - from, 0);
}

/**
 * The deletes at a table's edges that take the columns and rows a resize
 * lets go off its filter and sort state. No cell is moved by them.
 */
function shrinkEdits(table: TableModel, ref: CellRange): AxisEdit[] {
  const edits: AxisEdit[] = [];
  const last = (bottom: number) => bottom - (table.totalsRow ? 1 : 0);
  const rows = last(ref.bottom) - last(table.ref.bottom);
  if (rows < 0)
    edits.push({ axis: 'row', at: last(ref.bottom) + 1, count: rows });
  const cols = ref.right - table.ref.right;
  if (cols < 0) edits.push({ axis: 'col', at: ref.right + 1, count: cols });
  return edits;
}

/**
 * A table's filter or sort state grown with it: a range that ended on the
 * table's last data row or last column ends on the new one, and so does a
 * `<sortCondition>` when the table took rows in. Growing takes nothing
 * away, so every condition stays where it is.
 */
function grownFilter(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  was: { readonly bottom: number; readonly right: number },
  now: { readonly bottom: number; readonly right: number },
): string {
  const grown = (own: CellRange, rowsOnly: boolean): CellRange => ({
    ...own,
    bottom: own.bottom === was.bottom ? now.bottom : own.bottom,
    right: !rowsOnly && own.right === was.right ? now.right : own.right,
  });
  const edits: Edit[] = [];
  const [root, ...rest] = filterElements(markup, bindings);
  for (const element of [root!, ...rest]) {
    const local = localIn(element, NS_MAIN);
    // A sort state spans the data rows and the table's columns, as the
    // filter does; a condition is one column's, so only its rows move.
    const rowsOnly = local === 'sortCondition';
    if (element !== root && !rowsOnly && local !== 'sortState') continue;
    const { node } = element;
    const own = parseRange(getAttribute(node.attributes, 'ref') ?? '');
    if (!own) continue;
    const text = markup.slice(node.open.start, node.open.end);
    edits.push({
      start: node.open.start,
      end: node.open.end,
      text: editTag(text, [['ref', formatRange(grown(own, rowsOnly))]]),
    });
  }
  return splice(markup, edits);
}

/** Table columns a column edit adds (before column `index`, from 0) or removes (`from` to `to`). */
type ColumnChange =
  | { readonly index: number; readonly names: readonly string[] }
  | { readonly from: number; readonly to: number };

/** What a rewrite changes besides the range and the names, which it always writes. */
interface RewriteEdit {
  /** Columns going in or out. */
  readonly change?: ColumnChange | undefined;
  /** A column whose totals row settings are written, from 0. */
  readonly totalled?: number | undefined;
  /** A column whose name is written, from 0. */
  readonly renamed?: number | undefined;
  /** `<tableStyleInfo>` attributes to write. */
  readonly styled?: readonly (readonly [string, string | undefined])[];
  /** Write whether the table shows a totals row, which has just changed. */
  readonly totalsRow?: boolean;
  /** Whether the table now has a header row, when that has just changed. */
  readonly headerRow?: boolean;
  /** A column whose filter button is shown or hidden, from 0. */
  readonly buttoned?: number | undefined;
}

/**
 * A read table part with its range, filter, sort state and formulas as they
 * are now, and its table columns changed. New columns take ids after the
 * highest one; the others keep their markup.
 */
function rewrite(
  origin: Origin,
  table: TableModel,
  current: Current,
  edit: RewriteEdit = {},
): string {
  const { change, totalled, renamed, styled, totalsRow, headerRow, buttoned } =
    edit;
  const { text } = origin;
  const edits: Edit[] = [
    {
      ...origin.root,
      text: editTag(text.slice(origin.root.start, origin.root.end), [
        ['ref', formatRange(table.ref)],
        // A renamed table says its new name where the part says a name: a
        // part without the optional `name` attribute is left without one.
        ...(origin.names.name !== undefined
          ? ([['name', table.nameAttribute ?? table.name]] as const)
          : []),
        ...(origin.names.displayName !== undefined
          ? ([['displayName', table.name]] as const)
          : []),
        // Only where it has just changed: a part saying `totalsRowCount`
        // its own way (`0` for none) is left saying it everywhere else.
        ...(totalsRow === undefined
          ? []
          : ([
              ['totalsRowCount', totalsRow ? '1' : undefined],
              // ExcelJS marks a table that had one this way (4.4.0,
              // measured 2026-12-15), and Excel opens it without repair.
              ['totalsRowShown', totalsRow ? undefined : '1'],
            ] as const)),
        // Written out both ways, as `serializeTable` writes it: leaving
        // it out means one header row to Excel, but ExcelJS 4.4.0 reads
        // a part without it as having none (measured 2026-12-15).
        ...(headerRow === undefined
          ? []
          : ([['headerRowCount', headerRow ? '1' : '0']] as const)),
      ]),
    },
  ];
  // A filter or sort state whose cells all go is `''`. A table with no
  // header row may hold neither: Excel repairs a file that keeps the
  // filter there (16.115.2, measured 2026-12-15).
  const button = (markup: string) =>
    buttoned === undefined
      ? markup
      : withFilterButton(markup, origin.bindings, table);
  if (origin.filter)
    edits.push({
      ...origin.filter,
      text: headerRow === false ? '' : button(current.filter!),
    });
  // A table whose part says no filter gets one where the schema puts it,
  // first among the children. Every column that draws no button says so
  // there, not only the one asked about: the table drew none at all
  // before, and the part must go on saying that of the others.
  else if (buttoned !== undefined && table.autoFilter)
    edits.push({
      start: origin.root.end,
      end: origin.root.end,
      text: newFilter(origin.bindings, table),
    });
  if (origin.sort) edits.push({ ...origin.sort, text: current.sort! });
  const gone = (column: number) =>
    change !== undefined &&
    'from' in change &&
    column >= change.from &&
    column <= change.to;
  origin.formulas.forEach((formula, i) => {
    if (current.formulas[i] !== formula.text && !gone(formula.column))
      edits.push(fillSlot(formula.slot, current.formulas[i]!));
  });
  if (totalled !== undefined) {
    const { span } = origin.columns!.items[totalled]!;
    edits.push({
      ...span,
      text: withTotal(
        text.slice(span.start, span.end),
        origin.columns!.bindings,
        table.totals?.[totalled],
      ),
    });
  }
  if (renamed !== undefined) {
    const { open } = origin.columns!.items[renamed]!;
    edits.push({
      ...open,
      text: editTag(text.slice(open.start, open.end), [
        ['name', table.columns[renamed]!],
      ]),
    });
  }
  if (styled) {
    const { open, at, name } = origin.style;
    // Only the attributes asked about are written: the rest of the
    // element, the ones a file left out included, stay as they were.
    if (open)
      edits.push({
        ...open,
        text: editTag(text.slice(open.start, open.end), styled),
      });
    // A part with no `<tableStyleInfo>` gets one where the schema puts
    // it, under a prefix the root binds to the main namespace. A part
    // with nowhere to put one is refused before this runs.
    else
      edits.push({
        start: at!,
        end: at!,
        text: editTag(`<${name}/>`, styled),
      });
  }
  if (change) {
    // planShift checked that there is one <tableColumn> per column.
    const { open, items, name } = origin.columns!;
    edits.push({
      ...open,
      text: editTag(text.slice(open.start, open.end), [
        ['count', String(table.columns.length)],
      ]),
    });
    if ('from' in change)
      for (const { span } of items.slice(change.from, change.to + 1))
        edits.push({ ...span, text: '' });
    else {
      let id = Math.max(
        0,
        ...items.map((c) => c.id).filter((n) => Number.isFinite(n)),
      );
      // Before the column at `index`, or, past the last one, at the end of
      // the list, where a resize takes new columns in.
      const start =
        items[change.index]?.span.start ?? items[items.length - 1]!.span.end;
      edits.push({
        start,
        end: start,
        text: change.names
          .map((n) => `<${name} id="${++id}" name="${escapeAttribute(n)}"/>`)
          .join(''),
      });
    }
  }
  return splice(text, edits);
}

/**
 * A `<tableColumn>` holding `total` where its totals row settings stood:
 * the two attributes and the `<totalsRowFormula>` child, which goes where
 * the old one was, else after a calculated column's formula, where the
 * schema puts it. `undefined` takes the total off, as Excel leaves the
 * column when the totals cell is cleared (`none`, measured 2026-11-22).
 * The column's other children — a calculated column's formula, `<extLst>`
 * — stay, and so does anything written among them.
 */
function withTotal(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  total: TableTotal | undefined,
): string {
  const node = outline(markup, Infinity);
  const open = editTag(markup.slice(node.open.start, node.open.end), [
    ['totalsRowLabel', total?.label],
    ['totalsRowFunction', total?.function],
  ]);
  // The column's own prefix, not the one this part's root would pick: a
  // file is free to spell the same namespace two ways, and a tag closed
  // under the other spelling would not be well-formed.
  const colon = node.name.indexOf(':');
  const prefix = colon === -1 ? '' : node.name.slice(0, colon + 1);
  const tag = `${prefix}totalsRowFormula`;
  const written =
    total?.formula === undefined
      ? ''
      : `<${tag}>${escapeText(total.formula)}</${tag}>`;
  // A column holding nothing writes its tag on itself, as Excel does: it
  // has no place to put a formula in, and none to take one out of.
  if (open.endsWith('/>'))
    return written === ''
      ? open
      : `${open.slice(0, -2)}>${written}</${node.name}>`;
  const edits: Edit[] = [];
  let held = false;
  let after = node.open.end;
  for (const child of children(enter(new Map(bindings), node))) {
    const local = localIn(child, NS_MAIN);
    // The schema puts the totals formula after the calculated column's.
    if (local === 'calculatedColumnFormula' && !held)
      after = child.node.close.end;
    if (local !== 'totalsRowFormula') continue;
    // The first of them takes the new formula; another one goes.
    edits.push({
      start: child.node.open.start,
      end: child.node.close.end,
      text: held ? '' : written,
    });
    held = true;
  }
  if (written !== '' && !held)
    edits.push({ start: after, end: after, text: written });
  if (written === '') {
    // What the column holds besides the total — comments and text among it.
    let rest = '';
    let at = node.open.end;
    for (const edit of edits) {
      rest += markup.slice(at, edit.start);
      at = edit.end;
    }
    rest += markup.slice(at, node.close.start);
    // The column held nothing else: close the tag on itself, as Excel writes it.
    if (rest.trim() === '') return `${open.slice(0, -1)}/>`;
  }
  return splice(markup, [{ ...node.open, text: open }, ...edits]);
}

/**
 * An `<autoFilter>` saying what `table` now says about its columns'
 * filter buttons. A table where any column hides one spells **every**
 * column out, each with one `<filterColumn>` of its own carrying an
 * explicit `hiddenButton`, in `colId` order: ExcelJS reads the list by
 * position and not by `colId` (`table-xform.js`, 4.4.0 measured
 * 2026-12-16 — a list naming only the hidden column came back as the
 * **first** column hidden), so a list it can only misread is not left
 * behind. A table every column of which draws its button says nothing
 * instead, as Excel writes one: the attributes that hide a button go
 * (`showButton="0"` hides one as surely as `hiddenButton="1"` does), and
 * an element left holding nothing else goes with them. What a column
 * filters by — `<filters>`, `<customFilters>`, `<top10>` — stays as it
 * was written, and so does anything written among the elements, an
 * element naming a column the table does not have included.
 */
/**
 * Why an `<autoFilter>` cannot have a column's button written into it,
 * or `undefined`. A markup-compatibility branch can carry a
 * `<filterColumn>` of its own, which nothing here reads: writing one
 * beside it would leave the column named twice, whichever branch the
 * reader takes. An element naming no column of the table cannot be put
 * in `colId` order either, and a reader going by the order the elements
 * stand in would take it for a column it is not.
 */
function whyFilterIsTangled(
  bindings: ReadonlyMap<string, string>,
  markup: string,
  columns: number,
): string | undefined {
  const node = outline(markup, Infinity);
  for (const child of children(enter(new Map(bindings), node))) {
    if (localIn(child, NS_MC) !== undefined)
      return 'holds a compatibility wrapper, which may hold what a column of it filters by';
    if (localIn(child, NS_MAIN) !== 'filterColumn') continue;
    const id = unsignedIntOf(getAttribute(child.node.attributes, 'colId'));
    if (id === undefined || id >= columns)
      return 'holds a `<filterColumn>` naming no column of the table';
  }
  return undefined;
}

/** The markup-compatibility namespace, whose branches hide markup. */
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function withFilterButton(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  table: TableModel,
): string {
  const node = outline(markup, Infinity);
  const root = enter(new Map(bindings), node);
  const buttons = filterButtons(table);
  /** Spans that go: a second element for a column, and emptied ones. */
  const gone: Edit[] = [];
  const held = new Set<number>();
  /** The elements this places, in the order the part writes them. */
  const kept: { id: number; open: Span; end: number; empty: boolean }[] = [];
  // Where the list ends, for a column whose element goes last.
  let end = node.open.end;
  for (const child of children(root)) {
    if (localIn(child, NS_MAIN) !== 'filterColumn') continue;
    const { open, close } = child.node;
    end = close.end;
    // Every element names a column of the table: the door this is
    // reached through refuses a filter holding one that does not.
    const id = unsignedIntOf(getAttribute(child.node.attributes, 'colId'))!;
    // The first element for a column answers for it; another one goes,
    // so the part cannot say two things about the same button.
    if (held.has(id)) {
      gone.push({ start: open.start, end: close.end, text: '' });
      continue;
    }
    held.add(id);
    // An element with nothing to say once its button is drawn again: no
    // children, no text of its own, and no attribute besides the column
    // it names and the two that hide a button.
    const empty =
      child.node.children.length === 0 &&
      markup.slice(open.end, close.start).trim() === '' &&
      child.node.attributes.every(
        (attribute) =>
          attribute.name === 'colId' ||
          attribute.name === 'hiddenButton' ||
          attribute.name === 'showButton',
      );
    kept.push({ id, open, end: close.end, empty });
  }
  // Every column says whether it draws a button as soon as one hides it
  // — and as soon as any element stays for what else it holds, since a
  // reader going by the order the elements stand in would take that one
  // for the first column. A list with nothing left in it is not written
  // at all, which is how Excel writes a filter every column of which
  // draws its button.
  const spell =
    buttons.some((shown) => !shown) || kept.some((column) => !column.empty);
  // Where no column spells its button out, every element the part held
  // was one saying nothing but a button that is drawn again: they go.
  const placed = spell ? kept : [];
  if (!spell)
    for (const column of kept)
      gone.push({ start: column.open.start, end: column.end, text: '' });
  const written = new Map<number, string>();
  const open = markup.slice(node.open.start, node.open.end);
  const tag = qualifiedIn(root.bindings, 'filterColumn');
  // The elements go in `colId` order, whatever order the part had them
  // in: each place the part keeps for one takes the next column up, so
  // anything written among them stays where it was. ExcelJS goes by
  // that order and not by `colId`, so a list out of order would have it
  // hiding the wrong column.
  const order = [...placed].sort((one, two) => one.id - two.id);
  const edits: Edit[] = [
    ...gone,
    ...placed.map(({ open: from, end: to }, at) => {
      const taking = order[at]!;
      const tail = markup.slice(taking.open.end, taking.end);
      return {
        start: from.start,
        end: to,
        text:
          editTag(markup.slice(taking.open.start, taking.open.end), [
            ['hiddenButton', buttons[taking.id]! ? '0' : '1'],
            ['showButton', undefined],
          ]) + tail,
      };
    }),
  ];
  // A column with no element of its own gets a leaf one, before the
  // place the first column past it now stands in.
  if (spell)
    for (const [id, shown] of buttons.entries()) {
      if (placed.some((column) => column.id === id)) continue;
      const at =
        placed[order.findIndex((other) => other.id > id)]?.open.start ?? end;
      const leaf = `<${tag} colId="${id}" hiddenButton="${shown ? 0 : 1}"/>`;
      written.set(at, `${written.get(at) ?? ''}${leaf}`);
    }
  // A filter written on itself holds no element, so every column of it
  // draws a button and the only change that reaches here is a hide: it
  // is opened for the list that hide now writes.
  if (open.endsWith('/>'))
    return `${open.slice(0, -2)}>${[...written.values()].join('')}</${node.name}>`;
  for (const [at, text] of written) edits.push({ start: at, end: at, text });
  // What the filter holds besides what goes — the columns that stay, a
  // sort state in a part that writes one there, comments and text.
  let rest = '';
  let at = node.open.end;
  for (const edit of [...gone].sort((one, two) => one.start - two.start)) {
    rest += markup.slice(at, edit.start);
    at = edit.end;
  }
  rest += markup.slice(at, node.close.start);
  // It held nothing else: close the tag on itself, as Excel writes it.
  if (rest.trim() === '' && written.size === 0) return `${open.slice(0, -1)}/>`;
  return splice(markup, edits);
}

/** The table again with one column putting `total` in the totals row. */
function totalled(
  table: TableModel,
  column: number,
  total: TableTotal | undefined,
): TableModel {
  const totals: (TableTotal | undefined)[] = [
    ...(table.totals ?? table.columns.map(() => undefined)),
  ];
  totals[column] = total;
  const { totals: _was, ...rest } = table;
  return totals.some((t) => t !== undefined) ? { ...rest, totals } : rest;
}

/**
 * An `<autoFilter>` for a table whose part has none: its range, and a
 * `<filterColumn>` for every column where any column hides its button.
 */
function newFilter(
  bindings: ReadonlyMap<string, string>,
  table: TableModel,
): string {
  return filterMarkup(
    qualifiedIn(bindings, 'autoFilter'),
    qualifiedIn(bindings, 'filterColumn'),
    table,
  );
}

/**
 * A whole `<autoFilter>` for `table`. A table every column of which draws
 * its button is written on itself, as Excel and XlsxWriter write one.
 * Where any column hides its button, **every** column gets a
 * `<filterColumn>` carrying an explicit `hiddenButton`: ExcelJS reads the
 * list **by position** and not by `colId` (`table-xform.js`, 4.4.0
 * measured 2026-12-16 — a lone `colId="1" hiddenButton="1"` came back as
 * the **first** column hidden and the rest unknown), so the only such
 * list it reads back is the whole one. That is the same reason
 * `headerRowCount` is written out either way.
 */
function filterMarkup(name: string, column: string, table: TableModel): string {
  const open = `<${name} ref="${formatRange(filteredRange(table))}"`;
  const buttons = filterButtons(table);
  if (buttons.every((shown) => shown)) return `${open}/>`;
  const columns = buttons
    .map(
      (shown, index) =>
        `<${column} colId="${index}" hiddenButton="${shown ? 0 : 1}"/>`,
    )
    .join('');
  return `${open}>${columns}</${name}>`;
}

/** The table again with one column showing or hiding its filter button. */
function buttoned(table: TableModel, column: number, on: boolean): TableModel {
  const buttons = filterButtons(table).map((shown, index) =>
    index === column ? on : shown,
  );
  const { buttons: _was, ...rest } = table;
  return {
    ...rest,
    // A button shown is a filter: a table whose part says none gets one.
    autoFilter: table.autoFilter || on,
    ...(buttons.some((shown) => !shown) ? { buttons } : {}),
  };
}

/** The parts of a read table part that edits change, as read. */
function currentOf(origin: Origin): Current {
  const { text } = origin;
  return {
    filter: origin.filter && text.slice(origin.filter.start, origin.filter.end),
    sort: origin.sort && text.slice(origin.sort.start, origin.sort.end),
    formulas: origin.formulas.map((f) => f.text),
  };
}

/**
 * A table part copied `dRow` rows down and `dCol` columns right as table
 * `to`: its id and names, its ranges (the table's, the filter's and the
 * sort's) moved, its column formulas rewritten by `translate`, its revision
 * ids (`xr:uid`, `xr3:uid`) dropped; the rest as written.
 */
function copiedPart(
  text: string,
  to: { readonly name: string; readonly id: number },
  dRow: number,
  dCol: number,
  translate: (formula: string) => string,
): string {
  const edits: Edit[] = [];
  const moved = (ref: string) => {
    const range = parseRange(ref);
    return range ? formatRange(offsetRange(range, dRow, dCol)) : ref;
  };
  const visit = (element: Located, root: boolean) => {
    const { node } = element;
    const values: [string, string | undefined][] = [];
    for (const { name } of node.attributes) {
      const colon = name.indexOf(':');
      if (
        colon !== -1 &&
        name.slice(colon + 1) === 'uid' &&
        isRevisionNamespace(element.bindings.get(name.slice(0, colon)))
      )
        values.push([name, undefined]);
    }
    const local = localIn(element, NS_MAIN);
    if (root)
      values.push(
        ['id', String(to.id)],
        ['name', to.name],
        ['displayName', to.name],
      );
    const ref = getAttribute(node.attributes, 'ref');
    if (
      ref !== undefined &&
      (root ||
        local === 'autoFilter' ||
        local === 'sortState' ||
        local === 'sortCondition')
    )
      values.push(['ref', moved(ref)]);
    if (values.length > 0)
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(text.slice(node.open.start, node.open.end), values),
      });
    if (local === 'calculatedColumnFormula' || local === 'totalsRowFormula') {
      edits.push(
        fillSlot(slotOf(text, node, 0), translate(textOf(text, node))),
      );
      return;
    }
    for (const child of children(element)) visit(child, false);
  };
  visit(enter(new Map(), outline(text, Infinity)), true);
  return splice(text, edits);
}

/** The table's cells without its totals row: what `<autoFilter>` covers. */
export function filteredRange(table: {
  readonly ref: CellRange;
  readonly totalsRow: boolean;
}): CellRange {
  if (!table.totalsRow) return table.ref;
  return { ...table.ref, bottom: table.ref.bottom - 1 };
}

/** A new table part, as Excel writes one. */
export function serializeTable(table: TableModel): string {
  const ref = formatRange(table.ref);
  const name = escapeAttribute(table.name);
  // `displayName` is the name formulas answer to; `name` is the handle the
  // object model uses, and ECMA-376 only *should* have them agree. Excel
  // writes them the same, so a table that said nothing else gets one name
  // twice; a table given a `nameAttribute` says both as it asked.
  const attribute =
    table.nameAttribute === undefined
      ? name
      : escapeAttribute(table.nameAttribute);
  let xml = `${XML_DECLARATION}<table xmlns="${NS_MAIN}" id="${table.id}" name="${attribute}" displayName="${name}" ref="${ref}"`;
  // Written even where it is the default: ECMA-376 reads a missing
  // `headerRowCount` as 1, but ExcelJS 4.4.0 reads it as "no header row"
  // (`header-row-count` is `undefined`, and `!== '1'` decides), so a table
  // of ours came back from it with its header row gone (measured
  // 2026-11-27). Excel reads both.
  xml += ` headerRowCount="${table.headerRow ? 1 : 0}"`;
  // Excel writes the totals row inside `ref` and counts it here, and leaves
  // it out of the filter range (measured 2026-11-21).
  // `totalsRowShown` says the table has had a totals row, which is what
  // a column saying what it totals means on a table showing none: this
  // and the rewrite below then write the same part for the same table.
  const shown = table.totals?.some((total) => total !== undefined);
  xml += table.totalsRow
    ? ' totalsRowCount="1">'
    : ` totalsRowShown="${shown ? 1 : 0}">`;
  if (table.autoFilter && table.headerRow)
    xml += filterMarkup('autoFilter', 'filterColumn', table);
  xml += `<tableColumns count="${table.columns.length}">`;
  table.columns.forEach((column, i) => {
    // Written whether or not the table shows a totals row: a table it
    // has been hidden on keeps what its columns total, so showing it
    // again brings them back, as ExcelJS keeps them (4.4.0, measured
    // 2026-12-15); Excel opens such a part without repair (16.115.2).
    // A table made without one totals nothing.
    const total = table.totals?.[i];
    let open = `<tableColumn id="${i + 1}" name="${escapeAttribute(column)}"`;
    if (total?.label !== undefined)
      open += ` totalsRowLabel="${escapeAttribute(total.label)}"`;
    if (total?.function !== undefined)
      open += ` totalsRowFunction="${total.function}"`;
    xml +=
      total?.function === 'custom' && total.formula !== undefined
        ? `${open}><totalsRowFormula>${escapeText(total.formula)}</totalsRowFormula></tableColumn>`
        : `${open}/>`;
  });
  xml += '</tableColumns>';
  const style = table.style;
  if (style) {
    const flag = (value: boolean) => (value ? '1' : '0');
    xml += '<tableStyleInfo';
    if (style.name !== undefined)
      xml += ` name="${escapeAttribute(style.name)}"`;
    xml +=
      ` showFirstColumn="${flag(style.showFirstColumn)}" showLastColumn="${flag(style.showLastColumn)}"` +
      ` showRowStripes="${flag(style.showRowStripes)}" showColumnStripes="${flag(style.showColumnStripes)}"/>`;
  }
  return `${xml}</table>`;
}

/** Excel's limit on table and column names. */
/**
 * A column of a table, as a structured reference spells it. Excel escapes
 * `[`, `]`, `#`, `'` and `@` with a `'`, and puts a name with a leading or
 * trailing space in brackets of its own, where the space is part of the name
 * (measured in Excel 16.115, 2026-11-22).
 */
export function columnReference(table: string, column: string): string {
  const escaped = column.replace(/['[\]#@]/gu, "'$&");
  return / $|^ /u.test(column)
    ? `${table}[[${escaped}]]`
    : `${table}[${escaped}]`;
}

/**
 * A formula of a table's totals row with the columns it reads written as
 * plain ranges (`SUBTOTAL(109,Sales[Q1])` as `SUBTOTAL(109,S!$B$2:$B$5)`),
 * which is what Excel's Convert to Range leaves there (16.118, measured
 * 2027-01-02). `undefined` where it says anything of the table besides:
 * nothing here works that out.
 */
export function withoutTable(
  formula: string,
  table: TableModel,
  sheet: string,
): string | undefined {
  // A name inside a string is not a reference.
  if (formula.includes('"')) return undefined;
  const top = table.ref.top + (table.headerRow ? 1 : 0);
  const bottom = table.ref.bottom - 1;
  let written = formula;
  table.columns.forEach((column, at) => {
    const name = columnName(table.ref.left + at);
    const reference = columnReference(table.name, column).replace(
      /[\\^$.*+?()[\]{}|]/g,
      '\\$&',
    );
    // `MySales[Q1]` ends the same way, and is another table's.
    written = written.replace(
      new RegExp(`(?<![\\p{L}\\p{N}_.\\\\!\\]])${reference}`, 'gu'),
      () => `${sheet}!$${name}$${top}:$${name}$${bottom}`,
    );
  });
  return written.includes('[') || mentionsTable(written, table.name)
    ? undefined
    : written;
}

/**
 * Whether a formula refers to a table by name (`Sales`, `Sales[Q1]`,
 * `sales[#All]`): the name, ignoring case, on its own or before `[`.
 * A match inside a string literal counts too, which errs on the safe side.
 */
export function mentionsTable(formula: string, name: string): boolean {
  const escaped = name.replace(/[.\\]/g, '\\$&');
  // Alone (`SUM(Sales)`) or with a column (`Sales[Q1]`), not a sheet
  // (`Sales!A1`), a function or part of a longer name; column names inside
  // brackets (`Other[Sales]`) are not tables.
  return new RegExp(
    `(?<![\\p{L}\\p{N}_.\\\\'])${escaped}(?![\\p{L}\\p{N}_.\\\\'!(])`,
    'iu',
  ).test(blankErrors(withoutBrackets(formula)));
}

/**
 * The formula with the table `from` named `to` wherever it names it
 * (ignoring case; alone or before `[`, as {@link mentionsTable} finds it),
 * outside strings, quoted sheet names and brackets. A table in another
 * workbook (`[1]!Sales`) is left alone.
 */
export function renameTableReferences(
  formula: string,
  from: string,
  to: string,
): string {
  const escaped = from.replace(/[.\\]/g, '\\$&');
  const name = new RegExp(
    `(?<![\\p{L}\\p{N}_.\\\\'!])${escaped}` +
      // Not a table: the first sheet of a 3-D reference (`Sales:Other!A1`).
      `(?!:[^\\s!:'"[\\],()]*!)(?![\\p{L}\\p{N}_.\\\\'!(])`,
    'giu',
  );
  const bare = blankErrors(masked(formula));
  let out = '';
  let last = 0;
  for (const match of bare.matchAll(name)) {
    out += formula.slice(last, match.index) + to;
    last = match.index + match[0].length;
  }
  return out + formula.slice(last);
}

/** Excel's error constants, longest first so `#NUM!` cannot shadow `#NULL!`. */
const ERRORS = [...ERROR_CODES]
  .sort((a, b) => b.length - a.length)
  .map((code) => code.replace(/[/?!]/g, '\\$&'))
  .join('|');

/**
 * The formula with its error constants blanked out (as spaces, keeping
 * every position): `#DIV/0!` holds a name a table may be called, and
 * `#N/A` holds two, but none of them is the table.
 */
function blankErrors(formula: string): string {
  return formula.replace(new RegExp(ERRORS, 'gi'), (error) =>
    ' '.repeat(error.length),
  );
}

/**
 * The formula with what strings, quoted sheet names and brackets hold
 * blanked out (as spaces, keeping every position), for searching names.
 */
function masked(formula: string): string {
  let out = '';
  let depth = 0;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (depth === 0 && (ch === '"' || ch === "'")) {
      const end = quoteEnd(formula, i);
      out +=
        ch + ' '.repeat(Math.max(0, Math.min(end, formula.length) - i - 1));
      if (end < formula.length) out += ch;
      i = end;
      continue;
    }
    if (depth > 0 && ch === "'") {
      out += '  '.slice(0, Math.min(2, formula.length - i));
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']' && depth > 0) depth--;
    out += depth > 0 && ch !== '[' ? ' ' : ch;
  }
  return out;
}

/**
 * Whether a formula holds a structured reference without a table name
 * (`[@a]`, `[[#This Row],[a]]`), which only reads inside its table.
 * `[1]!T[a]` and `[1]Sheet1!A1` name another workbook instead, and
 * brackets in strings (`"[]"`) or quoted sheet names are text.
 */
export function mentionsOwnTable(formula: string): boolean {
  // Outside brackets, quotes open strings and sheet names: emptied.
  const bare = withoutBrackets(formula).replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'/g,
    (quoted) => quoted[0]!.repeat(2),
  );
  return /(?<![\p{L}\p{N}_.\\\]])\[\](?![!'\p{L}\p{N}_.\\])/u.test(bare);
}

/**
 * The formula with what is inside brackets left out (`T[[#This Row],[a]]`
 * reads `T[]`); an apostrophe escapes the character after it, as in column
 * names (`T['[x']]`). Strings (`"["`) and quoted sheet names (`'[x]'!A1`)
 * outside brackets are copied as they are: a bracket there is text.
 */
function withoutBrackets(formula: string): string {
  let out = '';
  let depth = 0;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (depth === 0 && (ch === '"' || ch === "'")) {
      // To the closing quote; a doubled one is part of the text.
      let end = i + 1;
      while (end < formula.length) {
        if (formula[end] === ch) {
          if (formula[end + 1] !== ch) break;
          end++;
        }
        end++;
      }
      out += formula.slice(i, end + 1);
      i = end;
      continue;
    }
    if (depth > 0 && ch === "'") {
      i++;
      continue;
    }
    if (ch === '[') {
      if (depth++ === 0) out += ch;
    } else if (ch === ']') {
      if (depth > 0 && --depth === 0) out += ch;
    } else if (depth === 0) out += ch;
  }
  return out;
}

/** A calculated column, and the rows a resize gives it to fill. */
export interface TableFill {
  readonly col: number;
  /** The rows the resize takes in, both ends inside it. */
  readonly top: number;
  readonly bottom: number;
  /** Its first data row, which the formula is written for. */
  readonly first: number;
  /** The column formula as that first row reads it, stored form. */
  readonly formula: string;
}

/** A table some of whose columns a column edit deletes. */
export interface TableCut {
  readonly table: TableModel;
  /**
   * The name a formula calls it by (`displayName`), lower-cased. The
   * `name` attribute is not one: another table may be called that.
   */
  readonly names: readonly string[];
  /** The deleted columns' names, lower-cased. */
  readonly columns: ReadonlySet<string>;
}

/**
 * The formula with its structured references to deleted table columns made
 * `#REF!`, as Excel does: `T[b]`, `T[[#This Row],[b]]` and a column range
 * with `b` at one end (`T[[a]:[b]]`). A range around `b` (`T[[a]:[c]]`)
 * stays. References without a table name (`[b]`, in the table's own
 * formulas) count for `own`.
 */
export function dropColumnReferences(
  formula: string,
  cuts: readonly TableCut[],
  own?: TableCut,
): string {
  return mapStructured(formula, (name, inside, external) => {
    const cut = external
      ? undefined
      : name
        ? cuts.find((c) => c.names.includes(name.toLowerCase()))
        : own;
    return cut && namesColumn(inside, cut.columns) ? '#REF!' : undefined;
  });
}

/**
 * The formula with the column `from` of the table `names` called `to`
 * wherever a structured reference names it, as Excel does when a column is
 * renamed (measured 2026-11-22): `T[b]`, `T[[#Totals],[b]]`, `T[@b]` and a
 * column range's ends (`T[[a]:[b]]`). References without a table name
 * (`[b]`) count when `own`. Text and `INDIRECT("T[b]")` are left alone.
 */
export function renameColumnReferences(
  formula: string,
  names: readonly string[],
  from: string,
  to: string,
  own = false,
): string {
  return mapStructured(formula, (name, inside, external) => {
    if (external) return undefined;
    if (name ? !names.includes(name.toLowerCase()) : !own) return undefined;
    const body = renamedInside(inside, from, to);
    return body === undefined ? undefined : `${name}[${body}]`;
  });
}

/**
 * The formula with its structured references rewritten by `map`, which is
 * given the table's name as written (`''` for one without), the bracket
 * body, and whether the table is in another workbook (`[1]!T[b]`), and
 * returns what the whole reference becomes or `undefined` to leave it.
 * Strings and quoted sheet names are skipped.
 */
function mapStructured(
  formula: string,
  map: (name: string, inside: string, external: boolean) => string | undefined,
): string {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      const end = quoteEnd(formula, i);
      out += formula.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (ch !== '[') {
      out += ch;
      i++;
      continue;
    }
    const end = bracketEnd(formula, i);
    if (end === formula.length) {
      out += formula.slice(i);
      break;
    }
    const name = /[\p{L}\p{N}_.\\]*$/u.exec(out)![0];
    // `[1]!T[b]`, `[1]Sheet1!A1`: another workbook, named by its index,
    // and what follows is there.
    if (!name && /[!'\p{L}\p{N}_.\\]/u.test(formula[end + 1] ?? '')) {
      out += formula.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    // `[1]!T[b]` is a table in another workbook.
    const external = out.at(-name.length - 1) === '!' && name !== '';
    const text = map(name, formula.slice(i + 1, end), external);
    if (text === undefined) out += formula.slice(i, end + 1);
    else out = out.slice(0, out.length - name.length) + text;
    i = end + 1;
  }
  return out;
}

/**
 * The bracket body with the column `from` called `to`, or `undefined` when
 * it names no such column. The `#` items, the other columns and the spaces
 * between them stay as they are.
 */
function renamedInside(
  inside: string,
  from: string,
  to: string,
): string | undefined {
  const key = from.toLowerCase();
  const named = (item: string) => {
    const text = item.startsWith('@') ? item.slice(1) : item;
    return (
      !text.startsWith('#') &&
      text.replace(/'(.)/gsu, '$1').toLowerCase() === key
    );
  };
  const escaped = to.replace(/['[\]#@]/gu, "'$&");
  let body = trimSpaces(inside);
  if (body.startsWith('@')) body = trimSpaces(body.slice(1));
  if (!body.startsWith('[')) {
    // One item: the body itself, past a leading `@` that is no part of it.
    const item = inside.startsWith('@') ? inside.slice(1) : inside;
    // The item is the name itself: a space at either end belongs to it
    // (Excel read `T[b ]` as the column `b `, measured 2026-11-22).
    if (!named(item)) return undefined;
    // A name with a space at either end needs brackets of its own.
    const text = / $|^ /u.test(to) ? `[${escaped}]` : escaped;
    return `${inside.startsWith('@') ? '@' : ''}${text}`;
  }
  let out = '';
  let at = 0;
  let found = false;
  for (let i = 0; i < inside.length; i++) {
    if (inside[i] !== '[') continue;
    const end = bracketEnd(inside, i);
    const item = inside.slice(i + 1, end);
    // Inside brackets the item is the name itself: a space at either end
    // belongs to it (`Sales[[ a ]]` is not `Sales[a]`).
    if (named(item)) {
      const marked = item.startsWith('@') ? '@' : '';
      out += inside.slice(at, i + 1) + marked + escaped;
      at = end;
      found = true;
    }
    i = end;
  }
  return found ? out + inside.slice(at) : undefined;
}

/** Where a string or quoted sheet name opened at `start` closes. */
function quoteEnd(formula: string, start: number): number {
  const quote = formula[start];
  let end = start + 1;
  while (end < formula.length) {
    if (formula[end] === quote) {
      if (formula[end + 1] !== quote) break;
      end++;
    }
    end++;
  }
  return end;
}

/** Where the bracket opened at `start` closes; `'` escapes a character. */
function bracketEnd(formula: string, start: number): number {
  let depth = 0;
  for (let i = start; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === "'") i++;
    else if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i;
  }
  return formula.length;
}

/**
 * Whether a structured reference's inside names one of `columns`. Spaces
 * may stand inside the outer brackets and around each bracketed item
 * (`T[ [#Data], [ b ] ]`); a plain column name (`T[b c]`) is taken as it is.
 * Only U+0020 counts as such a space; other white space belongs to the name.
 */
function namesColumn(inside: string, columns: ReadonlySet<string>): boolean {
  let body = trimSpaces(inside);
  if (body.startsWith('@')) body = trimSpaces(body.slice(1));
  const items: string[] = [];
  if (body.startsWith('[')) {
    for (let i = 0; i < body.length; i++) {
      if (body[i] !== '[') continue;
      const end = bracketEnd(body, i);
      items.push(body.slice(i + 1, end));
      i = end;
    }
  } else items.push(inside.startsWith('@') ? inside.slice(1) : inside);
  // `T[[@b]]` marks the row, not the column: the `@` is no part of a name
  // (one that starts with `@` is escaped `'@`).
  const named = (item: string) => {
    const text = item.startsWith('@') ? item.slice(1) : item;
    return (
      !text.startsWith('#') &&
      columns.has(text.replace(/'(.)/gsu, '$1').toLowerCase())
    );
  };
  // Inside brackets the item is the name itself, spaces and all; the
  // spaces around a bare one (`T[ b ]`) are the formula's.
  return items.some((item) => named(item));
}

/** Strips the formula grammar's spaces (U+0020 only: an NBSP may end a column name). */
function trimSpaces(text: string): string {
  return text.replace(/^ +| +$/gu, '');
}

export const MAX_TABLE_NAME_LENGTH = 255;

/**
 * Excel's rules for a table name: a letter, `_` or `\` first, then letters,
 * digits, `_` and `.`; not a cell reference in either style, nor `R` or `C`.
 * Uniqueness across the workbook is checked by the caller.
 */
export function checkTableName(name: unknown): asserts name is string {
  checkExcelName(name, 'table name');
}

/**
 * Excel's rules for a name, which a table and a defined name share:
 * `kind` names the thing being checked, for the message.
 */
export function checkExcelName(
  name: unknown,
  kind: string,
): asserts name is string {
  if (typeof name !== 'string') throw new TypeError('name must be a string');
  if (name.length === 0 || name.length > MAX_TABLE_NAME_LENGTH)
    throw new WriteError(
      `${kind} must have 1–${MAX_TABLE_NAME_LENGTH} characters`,
    );
  if (!/^[\p{L}_\\][\p{L}\p{N}_.]*$/u.test(name))
    throw new WriteError(
      `${kind} "${name}" must start with a letter, _ or \\ and hold only letters, digits, _ and .`,
    );
  if (/^_xlnm\./i.test(name))
    throw new WriteError(
      `${kind} "${name}" is reserved for Excel's built-in names`,
    );
  if (
    /^[a-z]{1,3}\d+$/i.test(name) ||
    /^r\d*c\d*$/i.test(name) ||
    /^[rc]$/i.test(name)
  )
    throw new WriteError(
      `${kind} "${name}" reads as a cell reference; choose another`,
    );
  // A formula cannot name a table `TRUE`: Excel takes the name and writes
  // the structured references as `TRUE_` instead (2026-11-22 measured).
  if (/^(?:true|false)$/i.test(name))
    throw new WriteError(
      `${kind} "${name}" reads as a logical value; choose another`,
    );
}

/**
 * Why `name` breaks Excel's rules for a table name or a defined name, or
 * `undefined`. {@link checkExcelName} says the same by throwing; this is
 * for a caller that wants to hear it before it changes anything.
 */
export function whyExcelNameIsWrong(
  name: unknown,
  kind: string,
): string | undefined {
  try {
    checkExcelName(name, kind);
  } catch (error) {
    return (error as Error).message;
  }
  return undefined;
}

/**
 * Why `columns` break Excel's rules for one table's column names, or
 * `undefined`. {@link checkColumnNames} says the same by throwing.
 */
export function whyColumnNamesAreWrong(
  columns: readonly string[],
): string | undefined {
  try {
    checkColumnNames(columns);
  } catch (error) {
    return (error as Error).message;
  }
  return undefined;
}

/** Excel's rules for the column names of one table. */
export function checkColumnNames(columns: readonly string[]): void {
  const seen = new Set<string>();
  for (const column of columns) {
    if (typeof column !== 'string')
      throw new TypeError('column names must be strings');
    if (column.trim() === '' || column.length > MAX_TABLE_NAME_LENGTH)
      throw new WriteError(
        `a table column name must have 1–${MAX_TABLE_NAME_LENGTH} characters, not only spaces`,
      );
    // eslint-disable-next-line no-control-regex -- control characters are what is refused
    if (/[\u0000-\u001F]/.test(column))
      throw new WriteError(
        `table column name ${JSON.stringify(column)} holds a line break or control character`,
      );
    assertXmlText(column);
    const key = column.toLowerCase();
    if (seen.has(key))
      throw new WriteError(
        `table column name "${column}" is used twice (names ignore case)`,
      );
    seen.add(key);
  }
}

interface Item {
  readonly relationshipId: string | undefined;
  /** Original `<tablePart>` markup, for items read from the file. */
  readonly xml: string | undefined;
  table: TableModel | undefined;
  readonly partName: string | undefined;
  readonly isTablePart: boolean;
  /** The part text of a table added here, or of a read one that moved. */
  text?: string;
  /** The part as read, for a table read from the file (read again once its columns change). */
  origin?: Origin;
  /** The parts of the read part as they are now (moved by row edits). */
  current?: Current;
  /** The part text as read, when it could not be modelled. */
  readonly unread?: string;
}

interface Span {
  readonly start: number;
  readonly end: number;
}

/** A read table part, and where the parts that hold references are in it. */
interface Origin {
  readonly text: string;
  /** Whether the `<table>` holds a child from outside the main namespace. */
  readonly unknown: boolean;
  /** The root start tag. */
  readonly root: Span;
  /** The namespace bindings in effect inside the root. */
  readonly bindings: ReadonlyMap<string, string>;
  /** The root's name attributes, as written (either may be absent). */
  readonly names: {
    readonly name: string | undefined;
    readonly displayName: string | undefined;
  };
  /** `<autoFilter>` and `<sortState>`, whole. */
  readonly filter?: Span;
  readonly sort?: Span;
  /** Column formulas (`calculatedColumnFormula`, `totalsRowFormula`). */
  readonly formulas: readonly {
    readonly slot: TextSlot;
    readonly text: string;
    /** Whether it holds elements, which rewriting it would lose. */
    readonly extras: boolean;
    /** A calculated column's formula (else a totals row cell's). */
    readonly calculated: boolean;
    /** Whether it is entered as an array formula (`array="1"`). */
    readonly array: boolean;
    /** The column it belongs to, from 0. */
    readonly column: number;
  }[];
  /** `tableType` is `worksheet` (not a query or XML map table). */
  readonly plain: boolean;
  /** Where the part says how the table is drawn, or where it would. */
  readonly style: {
    /** Its start tag, where the attributes are, when the part has one. */
    readonly open?: Span;
    /**
     * Where a new `<tableStyleInfo>` goes — after `<tableColumns>`, which
     * is where the schema puts it (before `<extLst>`). Absent on a part
     * with no `<tableColumns>`, which has nowhere to put one.
     */
    readonly at?: number;
    /**
     * How a new one is spelled where it would go; `undefined` where the
     * part does not bind the namespace this writes (Strict OOXML).
     */
    readonly name?: string;
    /**
     * Whether the part says how the table is drawn somewhere this cannot
     * edit: inside an `<mc:AlternateContent>` branch, or more than once.
     * Writing beside such an element would leave the table with two.
     */
    readonly tangled: boolean;
  };
  /** `<tableColumns>`: its start tag and each `<tableColumn>`, whole. */
  readonly columns?: {
    readonly open: Span;
    readonly items: readonly {
      readonly span: Span;
      /** Its start tag, where its name is. */
      readonly open: Span;
      readonly id: number;
    }[];
    /** How the part spells `tableColumn`. */
    readonly name: string;
    /** The namespace bindings in effect inside `<tableColumns>`. */
    readonly bindings: ReadonlyMap<string, string>;
  };
}

interface Current {
  filter: string | undefined;
  sort: string | undefined;
  formulas: string[];
}

/** What a row or column edit does to a sheet's tables. */
export interface TablePlan {
  /** Why it cannot be done, if it cannot. */
  readonly reason?: string;
  /** Tables whose cells are all deleted, which go with them. */
  readonly removed: readonly TableModel[];
  /** Tables losing some of their columns (a column delete). */
  readonly cut: readonly TableCut[];
}

/**
 * A SpreadsheetML element's name as written where `bindings` hold, or
 * `undefined` where they bind the namespace to nothing — a part written
 * in Strict OOXML, which xcelljs reads but does not write into.
 */
function spelledIn(
  bindings: ReadonlyMap<string, string>,
  local: string,
): string | undefined {
  if (bindings.get('') === NS_MAIN) return local;
  const bound = [...bindings].find(([, uri]) => uri === NS_MAIN);
  return bound && `${bound[0]}:${local}`;
}

/** A SpreadsheetML element's name as written where `bindings` hold (`tableColumns` found it there, so a prefix is bound). */
function qualifiedIn(
  bindings: ReadonlyMap<string, string>,
  local: string,
): string {
  return spelledIn(bindings, local)!;
}

/** How many `<tableStyleInfo>` elements stand anywhere under `element`. */
function stylesUnder(element: Located): number {
  let found = 0;
  for (const child of children(element)) {
    if (localIn(child, NS_MAIN) === 'tableStyleInfo') found++;
    found += stylesUnder(child);
  }
  return found;
}

/** Reads where a table part holds references. */
function readOrigin(text: string): Origin {
  // Read by parseTable already, so well-formed.
  const node = outline(text, Infinity);
  const root = enter(new Map(), node);
  let filter: Span | undefined;
  let sort: Span | undefined;
  const formulas: Origin['formulas'][number][] = [];
  let columns: Origin['columns'];
  let styleOpen: Span | undefined;
  let styleAt: number | undefined;
  const placed = (element: Located): Span => ({
    start: element.node.open.start,
    end: element.node.close.end,
  });
  let unknown = false;
  for (const child of children(root)) {
    const local = localIn(child, NS_MAIN);
    // A compatibility wrapper (`mc:AlternateContent`) or anything else
    // from outside the main namespace may hold a filter, a sort state or
    // columns of its own, which nothing here reads.
    if (local === undefined) unknown = true;
    if (local === 'autoFilter') filter ??= placed(child);
    else if (local === 'sortState') sort ??= placed(child);
    // The last of them, which is the one the model was read from: a
    // part with two is not a part Excel writes, but the one that is
    // edited had better be the one that is answered with.
    else if (local === 'tableStyleInfo') styleOpen = child.node.open;
    else if (local === 'tableColumns') {
      styleAt ??= child.node.close.end;
      const list = children(child).filter(
        (column) => localIn(column, NS_MAIN) === 'tableColumn',
      );
      columns ??= {
        open: child.node.open,
        items: list.map((column) => ({
          span: placed(column),
          open: column.node.open,
          id: Number(getAttribute(column.node.attributes, 'id')),
        })),
        name: qualifiedIn(child.bindings, 'tableColumn'),
        bindings: child.bindings,
      };
      list.forEach((column, index) => {
        for (const part of children(column)) {
          const name = localIn(part, NS_MAIN);
          if (name !== 'calculatedColumnFormula' && name !== 'totalsRowFormula')
            continue;
          formulas.push({
            slot: slotOf(text, part.node, 0),
            text: textOf(text, part.node),
            // A comment there is no element of the formula, and rewriting
            // the text would lose it the same way.
            extras:
              part.node.children.length > 0 ||
              text
                .slice(part.node.open.end, part.node.close.start)
                .includes('<!--'),
            calculated: name === 'calculatedColumnFormula',
            array: isTrue(getAttribute(part.node.attributes, 'array')),
            column: index,
          });
        }
      });
    }
  }
  const spelled = spelledIn(root.bindings, 'tableStyleInfo');
  const type = getAttribute(node.attributes, 'tableType');
  return {
    text,
    unknown,
    root: { start: node.open.start, end: node.open.end },
    bindings: root.bindings,
    names: {
      name: getAttribute(node.attributes, 'name'),
      displayName: getAttribute(node.attributes, 'displayName'),
    },
    ...(filter && { filter }),
    ...(sort && { sort }),
    formulas,
    plain: type === undefined || type === 'worksheet',
    ...(columns && { columns }),
    style: {
      ...(styleOpen && { open: styleOpen }),
      ...(styleAt !== undefined && { at: styleAt }),
      ...(spelled === undefined ? {} : { name: spelled }),
      // Every one the part holds, however deep, against the one found
      // among the root's own children.
      tangled: stylesUnder(root) !== (styleOpen ? 1 : 0),
    },
  };
}

/**
 * A sheet's tables: the `<tableParts>` element and the table parts it points
 * to. Items read from a file keep their markup and their parts stay
 * untouched (P2); a table that cannot be modelled is kept but not listed.
 * New tables get a part, a relationship and a `<tablePart>` (applied on
 * write), and removed ones lose all three.
 */
export class SheetTables {
  private readonly items = new Set<Item>();
  private tableParts = 0;
  private modified = false;
  private readonly scope: Scope;
  private readonly addedRelationships = new Map<string, Relationship>();
  /** Relationship ids to remove from the sheet's `.rels`. */
  private readonly removedIds = new Set<string>();
  private readonly removedParts = new Set<string>();

  constructor(
    markup: string | undefined,
    ns: Spelling,
    sources: readonly TableSource[],
    private readonly ids: RelationshipIds,
  ) {
    this.scope = Scope.of(ns);
    if (!markup) return;
    const byId = new Map(sources.map((s) => [s.relationshipId, s]));
    const root = outline(markup, 1);
    const scope = (this.scope = this.scope.enter(root.attributes));
    for (const child of root.children) {
      const inner = scope.enter(child.attributes);
      const isTablePart = inner.local(child.name) === 'tablePart';
      const relationshipId = isTablePart
        ? inner.relationshipAttribute(child.attributes, 'id')
        : undefined;
      const source =
        relationshipId === undefined ? undefined : byId.get(relationshipId);
      const table = source && parseTable(source.text);
      const origin = table && readOrigin(source.text);
      this.insert({
        relationshipId,
        xml: markup.slice(child.open.start, child.close.end),
        table,
        partName: source?.partName,
        isTablePart,
        ...(origin && { origin, current: currentOf(origin) }),
        ...(source && !table && { unread: source.text }),
      });
    }
  }

  get isModified(): boolean {
    return this.modified;
  }

  /** Number of `<tablePart>` elements. */
  get size(): number {
    return this.tableParts;
  }

  /** The tables, in file order. */
  list(): TableModel[] {
    const tables = [];
    for (const item of this.items) if (item.table) tables.push(item.table);
    return tables;
  }

  /** The table named `name` (ignoring case), if any. */
  find(name: string): TableModel | undefined {
    const key = name.toLowerCase();
    return this.list().find((t) => t.name.toLowerCase() === key);
  }

  /** A table overlapping `range`, if any, other than `except`. */
  overlapping(range: CellRange, except?: TableModel): TableModel | undefined {
    return this.list().find((t) => t !== except && overlaps(t.ref, range));
  }

  /** The column name a header cell must hold, if the cell is one. */
  headerAt(row: number, col: number): string | undefined {
    if (this.tableParts === 0) return undefined;
    for (const { table } of this.items) {
      if (!table?.headerRow) continue;
      const { top, left, right } = table.ref;
      if (row === top && col >= left && col <= right)
        return table.columns[col - left];
    }
    return undefined;
  }

  /**
   * The table whose totals row holds this cell, or `undefined`. Excel writes
   * those cells from the table part and rewrites the part from them, so a
   * value xcelljs does not put there would leave the two disagreeing.
   */
  totalsAt(row: number, col: number): string | undefined {
    if (this.tableParts === 0) return undefined;
    for (const { table } of this.items) {
      if (!table?.totalsRow) continue;
      const { bottom, left, right } = table.ref;
      if (row === bottom && col >= left && col <= right) return table.name;
    }
    return undefined;
  }

  /**
   * Why {@link setTotal} cannot write this column's total, or `undefined`.
   * Nothing is changed either way: the part is rewritten into a local and
   * thrown away, so a rewrite this part cannot take is found here, before
   * the first of a commit's writes goes in, rather than halfway through.
   */
  whyTotalIsStuck(
    table: TableModel,
    column: number,
    total: TableTotal | undefined,
  ): string | undefined {
    const item = [...this.items].find((i) => i.table === table);
    if (!item?.origin) return undefined;
    for (const formula of item.origin.formulas)
      if (!formula.calculated && formula.column === column && formula.extras)
        return `the totals formula of column "${table.columns[column]}" holds elements xcelljs does not model, which rewriting it would lose`;
    this.rewrittenTotal(item, totalled(table, column, total), column);
    return undefined;
  }

  /**
   * Writes what one column puts in the totals row, in the part: the two
   * attributes and the formula. The cell is the caller's to write — Excel
   * keeps the two saying the same thing.
   */
  setTotal(
    table: TableModel,
    column: number,
    total: TableTotal | undefined,
  ): void {
    const item = [...this.items].find((i) => i.table === table)!;
    const now = totalled(table, column, total);
    // Everything the write needs, before the item holds any of it: a part
    // this cannot rewrite leaves the table as it was, not half written.
    const written = item.origin
      ? this.rewrittenTotal(item, now, column)
      : undefined;
    item.table = now;
    this.modified = true;
    item.text = written ? written.text : serializeTable(now);
    if (written) {
      item.origin = written.origin;
      item.current = written.current;
    }
  }

  /** The part again with one column's total written, and how it reads back. */
  private rewrittenTotal(
    item: Item,
    now: TableModel,
    column: number,
  ): { text: string; origin: Origin; current: Current } {
    // The column's own formulas may have moved since the part was read,
    // and their slots are inside what this rewrites: write what they say
    // now first, so the two edits cannot overlap.
    const moved = rewrite(item.origin!, now, item.current!);
    const first = readOrigin(moved);
    const text = rewrite(first, now, currentOf(first), { totalled: column });
    // The formula slots of the part just written are not the old part's.
    const origin = readOrigin(text);
    return { text, origin, current: currentOf(origin) };
  }

  /**
   * Why {@link setStyle} cannot write how this table is drawn, or
   * `undefined`. Nothing is changed either way: as with
   * {@link whyTotalIsStuck}, the part is rewritten into a local and
   * thrown away, so a part this cannot take is found before the first of
   * a commit's writes goes in.
   */
  whyStyleIsStuck(
    table: TableModel,
    style: TableStyle,
    attributes: readonly (readonly [string, string | undefined])[],
  ): string | undefined {
    const item = [...this.items].find((i) => i.table === table);
    if (!item?.origin) return undefined;
    const { open, at, name, tangled } = item.origin.style;
    if (tangled)
      return 'the table part says how the table is drawn somewhere xcelljs does not write — inside an <mc:AlternateContent> branch, or more than once — and writing beside it would leave the table with two';
    if (!open && (at === undefined || name === undefined))
      return name === undefined
        ? 'the table part is written in Strict OOXML, which xcelljs reads but does not write into'
        : 'the table part holds no <tableColumns>, so there is nowhere to say how the table is drawn';
    this.rewrittenStyle(item, { ...table, style }, attributes);
    return undefined;
  }

  /** Writes how the table is drawn (`<tableStyleInfo>`) in the part. */
  setStyle(
    table: TableModel,
    style: TableStyle,
    attributes: readonly (readonly [string, string | undefined])[],
  ): void {
    const item = [...this.items].find((i) => i.table === table)!;
    const now = { ...table, style };
    // Everything the write needs, before the item holds any of it: a part
    // this cannot rewrite leaves the table as it was, not half written.
    const written = item.origin
      ? this.rewrittenStyle(item, now, attributes)
      : undefined;
    item.table = now;
    this.modified = true;
    item.text = written ? written.text : serializeTable(now);
    if (written) {
      item.origin = written.origin;
      item.current = written.current;
    }
  }

  /**
   * Why {@link setFilterButton} cannot show or hide this column's filter
   * button, or `undefined`. Nothing is changed either way: as with
   * {@link whyStyleIsStuck}, the part is rewritten into a local and
   * thrown away, so a part this cannot take is found before the first of
   * a commit's writes goes in.
   */
  whyFilterButtonIsStuck(
    table: TableModel,
    column: number,
    on: boolean,
  ): string | undefined {
    if (on && !table.headerRow)
      return `table "${table.name}" has no header row, which is where a filter button is drawn`;
    const why = this.whyFilterIsStuck(table);
    if (why) return why;
    const item = [...this.items].find((i) => i.table === table);
    if (item?.origin)
      this.rewrittenButton(item, buttoned(table, column, on), column);
    return undefined;
  }

  /**
   * Why no column's filter button can be written into this table's part,
   * or `undefined` — everything {@link whyFilterButtonIsStuck} refuses
   * that is the part's own and not one column's. A caller about to move
   * the table's columns asks this instead, since the column it means to
   * write is not one of them yet.
   */
  whyFilterIsStuck(table: TableModel): string | undefined {
    const item = [...this.items].find((i) => i.table === table);
    if (!item?.origin) return undefined;
    if (spelledIn(item.origin.bindings, 'autoFilter') === undefined)
      return 'the table part is written in Strict OOXML, which xcelljs reads but does not write into';
    // A filter can stand inside a compatibility wrapper, where nothing
    // here reads it: writing beside it would leave the table with two.
    if (item.origin.unknown)
      return `table "${table.name}" holds markup xcelljs does not model, which may hold its filter`;
    const tangled =
      item.current?.filter === undefined
        ? undefined
        : whyFilterIsTangled(
            item.origin.bindings,
            item.current.filter,
            table.columns.length,
          );
    return tangled && `the filter of table "${table.name}" ${tangled}`;
  }

  /**
   * Shows or hides one column's filter button in the part. A table whose
   * part says no filter gets an `<autoFilter>` when a button is shown;
   * what the columns filter by is left as the part says it.
   */
  setFilterButton(table: TableModel, column: number, on: boolean): void {
    const item = this.itemFor(table);
    const now = buttoned(table, column, on);
    // Everything the write needs, before the item holds any of it: a part
    // this cannot rewrite leaves the table as it was, not half written.
    const written = item.origin
      ? this.rewrittenButton(item, now, column)
      : undefined;
    item.table = now;
    this.modified = true;
    item.text = written ? written.text : serializeTable(now);
    if (written) {
      item.origin = written.origin;
      item.current = written.current;
    }
  }

  /** The part again with one column's filter button written, and how it reads back. */
  private rewrittenButton(
    item: Item,
    now: TableModel,
    column: number,
  ): { text: string; origin: Origin; current: Current } {
    const text = rewrite(item.origin!, now, item.current!, {
      buttoned: column,
    });
    // Writing the element moves everything after it, slots included.
    const origin = readOrigin(text);
    return { text, origin, current: currentOf(origin) };
  }

  /**
   * Shows or hides a table's totals row in the part: its range and the
   * two attributes that say whether it has one. The cells of the row are
   * the caller's to write or clear. What each column puts in the totals
   * row is left as the part says it, as ExcelJS leaves it (4.4.0,
   * measured 2026-12-15), so turning it back on brings the totals back.
   */
  setTotalsRow(table: TableModel, ref: CellRange): void {
    const item = this.itemFor(table);
    const now = { ...table, ref, totalsRow: !table.totalsRow };
    // Everything the write needs, before the item holds any of it.
    const written = item.origin
      ? this.rewrittenTotalsRow(item, now)
      : undefined;
    item.table = now;
    this.modified = true;
    item.text = written ? written.text : serializeTable(now);
    if (written) {
      item.origin = written.origin;
      item.current = written.current;
    }
  }

  /**
   * Shows or hides a table's header row: its range starts a row lower or
   * higher, the part says `headerRowCount`, and a table left without a
   * header row lets its filter go with it.
   */
  setHeaderRow(table: TableModel, ref: CellRange): void {
    const item = this.itemFor(table);
    const headerRow = !table.headerRow;
    const now = {
      ...table,
      ref,
      headerRow,
      autoFilter: headerRow && table.autoFilter,
    };
    // Everything the write needs, before the item holds any of it.
    const written = item.origin
      ? this.rewrittenHeaderRow(item, now)
      : undefined;
    item.table = now;
    this.modified = true;
    item.text = written ? written.text : serializeTable(now);
    if (written) {
      item.origin = written.origin;
      item.current = written.current;
    }
  }

  /**
   * Why hiding a table's header row cannot go ahead, or `undefined`: what
   * the filter and the sort state say goes with the header row, and only
   * what Excel puts back by itself may go.
   */
  whyHeaderRowIsStuck(table: TableModel): string | undefined {
    const { origin, current } = this.itemFor(table);
    // A table made here has no part read yet, so it holds neither.
    if (!origin) return undefined;
    if (current!.sort)
      return `table "${table.name}" holds a sort state, which hiding its header row would take with it`;
    // A filter can stand inside a compatibility wrapper, where nothing
    // here reads it — and a part that keeps one with no header row is
    // one Excel repairs, so such a part is left alone.
    if (origin.unknown)
      return `table "${table.name}" holds markup xcelljs does not model, which may hold its filter, so its header row cannot be hidden`;
    if (current!.filter === undefined) return undefined;
    for (const element of filterElements(current!.filter, origin.bindings)) {
      const name = localIn(element, NS_MAIN);
      // `hiddenButton` is a button that is not drawn, which a table
      // without a header row draws none of anyway; ExcelJS writes one
      // for every column (4.4.0, measured 2026-12-15). Anything else
      // says which rows show.
      if (name !== 'autoFilter' && name !== 'filterColumn')
        return `table "${table.name}" is filtered, which hiding its header row would take with it`;
      if (name === 'filterColumn' && children(element).length > 0)
        return `table "${table.name}" is filtered, which hiding its header row would take with it`;
    }
    return undefined;
  }

  /** The part again with the header row written, and how it reads back. */
  private rewrittenHeaderRow(
    item: Item,
    now: TableModel,
  ): { text: string; origin: Origin; current: Current } {
    const text = rewrite(item.origin!, now, item.current!, {
      headerRow: now.headerRow,
    });
    // Writing the attribute moves everything after it, slots included.
    const origin = readOrigin(text);
    return { text, origin, current: currentOf(origin) };
  }

  /** The part again with the toggle written, and how it reads back. */
  private rewrittenTotalsRow(
    item: Item,
    now: TableModel,
  ): { text: string; origin: Origin; current: Current } {
    const text = rewrite(item.origin!, now, item.current!, {
      totalsRow: now.totalsRow,
    });
    // Writing the attributes moves everything after them, slots included.
    const origin = readOrigin(text);
    return { text, origin, current: currentOf(origin) };
  }

  /** The part again with the style written, and how it reads back. */
  private rewrittenStyle(
    item: Item,
    now: TableModel,
    attributes: readonly (readonly [string, string | undefined])[],
  ): { text: string; origin: Origin; current: Current } {
    const text = rewrite(item.origin!, now, item.current!, {
      styled: attributes,
    });
    // Writing the element moves everything after it, slots included.
    const origin = readOrigin(text);
    return { text, origin, current: currentOf(origin) };
  }

  /**
   * Takes the total off the column whose totals cell is being cleared, as
   * Excel does (it sets the column to `none`, measured 2026-11-22): the cell
   * and the part would otherwise disagree.
   */
  clearTotal(row: number, col: number): void {
    for (const item of this.items) {
      const table = item.table;
      if (!table?.totalsRow || !table.totals) continue;
      const { bottom, left, right } = table.ref;
      if (row !== bottom || col < left || col > right) continue;
      const column = col - left;
      if (table.totals[column] === undefined) continue;
      const totals = [...table.totals];
      totals[column] = undefined;
      item.table = { ...table, totals };
      this.modified = true;
      if (!item.origin) {
        item.text = serializeTable(item.table);
        continue;
      }
      // The column's own formulas may have moved since the part was read,
      // and their slots are inside what the clearing rewrites: write what
      // they say now first, so the two edits cannot overlap.
      const moved = rewrite(item.origin, item.table, item.current!);
      const origin = readOrigin(moved);
      item.text = rewrite(origin, item.table, currentOf(origin), {
        totalled: column,
      });
      // The formula slots of the part just written are not the old part's.
      item.origin = readOrigin(item.text);
      item.current = currentOf(item.origin);
    }
  }

  /**
   * Why {@link dropColumnReferences} cannot rewrite these tables' formulas
   * (one holds elements xcelljs does not model), or `undefined`.
   */
  checkColumnReferences(cuts: readonly TableCut[]): string | undefined {
    for (const { table, formula } of this.droppedReferences(cuts))
      if (formula.extras)
        return `a formula of table "${table.name}" holds elements xcelljs does not model, which rewriting it would lose`;
    return undefined;
  }

  /** Makes these tables' structured references to deleted table columns `#REF!`. */
  dropColumnReferences(cuts: readonly TableCut[]): void {
    for (const { item, formula, index, text } of this.droppedReferences(cuts)) {
      item.current!.formulas[index] = text;
      // The model says what the part says: a custom total reading a deleted
      // column becomes `#REF!` on both sides.
      const total = item.table!.totals?.[formula.column];
      if (!formula.calculated && total?.formula !== undefined) {
        const totals = [...item.table!.totals!];
        totals[formula.column] = { ...total, formula: text };
        item.table = { ...item.table!, totals };
      }
      item.text = rewrite(item.origin!, item.table!, item.current!);
      this.modified = true;
    }
    // A table added here has no part to rewrite: its model is the part, and
    // its custom totals are the only structured references it holds.
    for (const item of this.items) {
      const table = item.table;
      if (!table || item.origin || !table.totals) continue;
      const own = cuts.find((c) => c.table === table);
      const totals = table.totals.map((total, column) => {
        if (total?.formula === undefined) return total;
        // A deleted column's total goes with it.
        if (own?.columns.has(table.columns[column]!.toLowerCase()))
          return total;
        return {
          ...total,
          formula: dropColumnReferences(total.formula, cuts, own),
        };
      });
      if (totals.every((total, i) => total === table.totals![i])) continue;
      item.table = { ...table, totals };
      item.text = serializeTable(item.table);
      this.modified = true;
    }
  }

  /**
   * Why this sheet's table parts cannot follow `from` being renamed, or
   * `undefined`.
   */
  checkRename(from: string, to: string): string | undefined {
    for (const { table, formula } of this.renamedReferences(from, to))
      if (formula.extras)
        return `a formula of table "${table.name}" holds elements xcelljs does not model, which rewriting it would lose`;
    return undefined;
  }

  /**
   * Renames the table called `from`, if it is on this sheet, and the
   * structured references this sheet's table parts hold to it.
   */
  renameTable(from: string, to: string): void {
    const key = from.toLowerCase();
    const touched = new Set<Item>();
    for (const { item, formula, index, text } of this.renamedReferences(
      from,
      to,
    )) {
      item.current!.formulas[index] = text;
      // The model says what the part says: a custom total reading the table
      // names it on both sides.
      const total = item.table!.totals?.[formula.column];
      if (!formula.calculated && total?.formula !== undefined) {
        const totals = [...item.table!.totals!];
        totals[formula.column] = { ...total, formula: text };
        item.table = { ...item.table!, totals };
      }
      touched.add(item);
    }
    for (const item of this.items) {
      const table = item.table;
      if (!table) continue;
      if (table.name.toLowerCase() === key) {
        const { nameAttribute: _, ...rest } = table;
        item.table = { ...rest, name: to };
        touched.add(item);
      }
      // A table added here has no part to rewrite: its model is the part, and
      // its custom totals are the only structured references it holds.
      if (item.origin || !item.table!.totals) continue;
      const totals = item.table!.totals.map((total) =>
        total?.formula === undefined
          ? total
          : {
              ...total,
              formula: renameTableReferences(total.formula, from, to),
            },
      );
      if (
        totals.some(
          (total, i) => total?.formula !== item.table!.totals![i]?.formula,
        )
      ) {
        item.table = { ...item.table!, totals };
        touched.add(item);
      }
    }
    for (const item of touched) {
      item.text = item.origin
        ? rewrite(item.origin, item.table!, item.current!)
        : serializeTable(item.table!);
      this.modified = true;
    }
  }

  /** Formulas whose structured references to the renamed table would change. */
  private *renamedReferences(
    from: string,
    to: string,
  ): IterableIterator<{
    item: Item;
    table: TableModel;
    formula: Origin['formulas'][number];
    index: number;
    text: string;
  }> {
    for (const item of this.items) {
      const { table, origin, current } = item;
      if (!table || !origin || !current) continue;
      for (const [index, formula] of origin.formulas.entries()) {
        const before = current.formulas[index]!;
        const text = renameTableReferences(before, from, to);
        if (text !== before) yield { item, table, formula, index, text };
      }
    }
  }

  /** Formulas whose structured references to deleted columns would change. */
  private *droppedReferences(cuts: readonly TableCut[]): IterableIterator<{
    item: Item;
    table: TableModel;
    formula: Origin['formulas'][number];
    index: number;
    text: string;
  }> {
    for (const item of this.items) {
      const { table, origin, current } = item;
      if (!table || !origin || !current) continue;
      const own = cuts.find((c) => c.table === table);
      for (const [index, formula] of origin.formulas.entries()) {
        // A deleted column's formulas go with it.
        const column = table.columns[formula.column]?.toLowerCase();
        if (own && column !== undefined && own.columns.has(column)) continue;
        const before = current.formulas[index]!;
        const text = dropColumnReferences(before, cuts, own);
        if (text !== before) yield { item, table, formula, index, text };
      }
    }
  }

  /**
   * The column formulas of the tables read from the file, as they are
   * now, each saying whether it is a calculated column's (else a totals
   * row cell's).
   */
  *formulas(): IterableIterator<{
    table: string;
    formula: string;
    calculated: boolean;
  }> {
    for (const { table, origin, current } of this.items) {
      for (const [i, formula] of (current?.formulas ?? []).entries())
        yield {
          table: table!.name,
          formula,
          calculated: origin!.formulas[i]!.calculated,
        };
      // A table added here has no part to read yet: its totals formulas
      // are the model's. One xcelljs cannot read has neither.
      if (current || !table) continue;
      for (const total of table.totals ?? [])
        if (total?.formula !== undefined)
          yield {
            table: table.name,
            formula: total.formula,
            calculated: false,
          };
    }
  }

  /** Part names in use by these tables (read or added). */
  partNames(): string[] {
    const names = [];
    for (const item of this.items) if (item.partName) names.push(item.partName);
    return names;
  }

  /**
   * Adds a table, checked by the caller (name, cells, other features).
   * Overlapping another table of the sheet is refused here.
   */
  add(table: TableModel, partName: string, target: string): void {
    const hit = this.overlapping(table.ref);
    if (hit)
      throw new WriteError(
        `cannot add table "${table.name}" over ${formatRange(table.ref)}: it overlaps table "${hit.name}" (${formatRange(hit.ref)})`,
      );
    const relationshipId = this.ids.allocate();
    this.addedRelationships.set(relationshipId, {
      id: relationshipId,
      type: TABLE_RELATIONSHIP,
      target,
    });
    this.removedParts.delete(partName);
    this.insert({
      relationshipId,
      xml: undefined,
      table,
      partName,
      isTablePart: true,
      text: serializeTable(table),
    });
    this.modified = true;
  }

  /**
   * Says why table `name` cannot be copied whole, or `undefined`: a query
   * or XML table, and column formulas holding elements (rewritten for the
   * copy, they would lose them), are not copied. Nothing is changed.
   */
  checkCopy(name: string): string | undefined {
    const item = this.itemOf(name)!;
    const origin = item.origin;
    if (origin && !origin.plain)
      return `table "${item.table!.name}" is a query or XML table, which copying cannot carry yet`;
    if (origin?.formulas.some((f) => f.extras))
      return `a column formula of table "${item.table!.name}" holds elements, which copying it would lose`;
    return undefined;
  }

  /**
   * Copies table `name`, all of whose cells are copied `dRow` rows down and
   * `dCol` columns right, as Excel's paste does: a table `copy.name` with
   * id `copy.id` and a part of its own (`partName`, `target` from the
   * sheet), the part as it is now with its ranges moved, its column formulas
   * rewritten by `translate` (read from the new place, naming the copies of
   * the tables copied), and without revision ids. Check with {@link checkCopy}
   * first.
   */
  copy(
    name: string,
    copy: { readonly name: string; readonly id: number },
    dRow: number,
    dCol: number,
    translate: (formula: string) => string,
    partName: string,
    target: string,
  ): void {
    this.addCopy(
      this.copiedText(name, copy, dRow, dCol, translate),
      partName,
      target,
    );
  }

  /** The part of a copy of table `name` (see {@link copy}), for this sheet or another. */
  copiedText(
    name: string,
    copy: { readonly name: string; readonly id: number },
    dRow: number,
    dCol: number,
    translate: (formula: string) => string,
  ): string {
    const item = this.itemOf(name)!;
    return copiedPart(
      item.text ?? item.origin!.text,
      copy,
      dRow,
      dCol,
      translate,
    );
  }

  /** Whether a `<tablePart>` leads to no table xcelljs can read. */
  get hasUnread(): boolean {
    return [...this.items].some((i) => i.isTablePart && !i.table);
  }

  /** Adds a table from a copy's part (see {@link copiedText}), with its relationship. */
  addCopy(text: string, partName: string, target: string): void {
    const relationshipId = this.ids.allocate();
    this.addedRelationships.set(relationshipId, {
      id: relationshipId,
      type: TABLE_RELATIONSHIP,
      target,
    });
    this.removedParts.delete(partName);
    const origin = readOrigin(text);
    this.insert({
      relationshipId,
      xml: undefined,
      table: parseTable(text)!,
      partName,
      isTablePart: true,
      text,
      origin,
      current: currentOf(origin),
    });
    this.modified = true;
  }

  private itemOf(name: string): Item | undefined {
    const key = name.toLowerCase();
    return [...this.items].find((i) => i.table?.name.toLowerCase() === key);
  }

  /**
   * Removes the table named `name` with its part and relationship. Returns
   * the table, or `undefined` when there is none. Throws when its
   * `<tablePart>` is the last one and `<tableParts>` holds other elements.
   */
  remove(name: string): TableModel | undefined {
    const key = name.toLowerCase();
    const item = [...this.items].find(
      (i) => i.table?.name.toLowerCase() === key,
    );
    if (!item) return undefined;
    if (this.tableParts === 1 && this.items.size > 1)
      throw new WriteError(
        `cannot remove table "${item.table!.name}": it is the last one, and <tableParts> also holds elements that would be lost`,
      );
    this.items.delete(item);
    this.tableParts--;
    const id = item.relationshipId!;
    // An earlier write may already have put an added one in the package.
    this.addedRelationships.delete(id);
    this.removedIds.add(id);
    this.removedParts.add(item.partName!);
    this.modified = true;
    return item.table;
  }

  /**
   * Why this sheet's tables cannot follow the column `from` of `names`
   * being renamed, or `undefined`.
   */
  checkColumnRename(
    names: readonly string[],
    from: string,
    to: string,
  ): string | undefined {
    for (const { table, formula } of this.renamedColumns(names, from, to))
      if (formula.extras)
        return `a formula of table "${table.name}" holds elements xcelljs does not model, which rewriting it would lose`;
    return undefined;
  }

  /**
   * Names the column `from` of the table `names` `to`, in this sheet's
   * table parts: the column itself where it is one of them, and every
   * structured reference its formulas hold.
   */
  renameColumn(names: readonly string[], from: string, to: string): void {
    const key = from.toLowerCase();
    const touched = new Set<Item>();
    const renamed = new Map<Item, number>();
    for (const { item, formula, index, text } of this.renamedColumns(
      names,
      from,
      to,
    )) {
      item.current!.formulas[index] = text;
      // The model says what the part says: a custom total reading the
      // column names it on both sides.
      const total = item.table!.totals?.[formula.column];
      if (!formula.calculated && total?.formula !== undefined) {
        const totals = [...item.table!.totals!];
        totals[formula.column] = { ...total, formula: text };
        item.table = { ...item.table!, totals };
      }
      touched.add(item);
    }
    for (const item of this.items) {
      const table = item.table;
      if (!table) continue;
      // `names` holds the `displayName` alone, which is unique across the
      // workbook: this item is the table itself.
      const own = names.includes(table.name.toLowerCase());
      if (own) {
        // The caller found the column on this table, so it is here.
        const index = table.columns.findIndex(
          (column) => column.toLowerCase() === key,
        );
        const columns = [...table.columns];
        columns[index] = to;
        item.table = { ...table, columns };
        renamed.set(item, index);
        touched.add(item);
      }
      // A table added here has no part to rewrite: its model is the part,
      // and its custom totals are the only references it holds.
      if (item.origin || !item.table!.totals) continue;
      const totals = item.table!.totals.map((total) =>
        total?.formula === undefined
          ? total
          : {
              ...total,
              formula: renameColumnReferences(
                total.formula,
                names,
                from,
                to,
                own,
              ),
            },
      );
      if (
        totals.some(
          (total, i) => total?.formula !== item.table!.totals![i]?.formula,
        )
      ) {
        item.table = { ...item.table!, totals };
        touched.add(item);
      }
    }
    for (const item of touched) {
      if (!item.origin) {
        item.text = serializeTable(item.table!);
        this.modified = true;
        continue;
      }
      item.text = rewrite(item.origin, item.table!, item.current!, {
        renamed: renamed.get(item),
      });
      // The part now says the new name: every later rewrite starts from
      // it, or it would write the old one back.
      if (renamed.has(item)) {
        item.origin = readOrigin(item.text);
        item.current = currentOf(item.origin);
      }
      this.modified = true;
    }
  }

  /** Each read table formula the rename rewrites, with its new text. */
  private *renamedColumns(
    names: readonly string[],
    from: string,
    to: string,
  ): IterableIterator<{
    item: Item;
    table: TableModel;
    formula: Origin['formulas'][number];
    index: number;
    text: string;
  }> {
    for (const item of this.items) {
      const { table, origin, current } = item;
      if (!table || !origin || !current) continue;
      const own = names.includes(table.name.toLowerCase());
      for (const [index, formula] of origin.formulas.entries()) {
        const before = current.formulas[index]!;
        const text = renameColumnReferences(before, names, from, to, own);
        if (text !== before) yield { item, table, formula, index, text };
      }
    }
  }

  /** The item holding `table`, which came from {@link find} or {@link list}. */
  private itemFor(table: TableModel): Item {
    // By name, not by identity: dropping references to a column that goes
    // puts a new model on the item, and names are unique in a workbook.
    const key = table.name.toLowerCase();
    return [...this.items].find(
      (item) => item.table?.name.toLowerCase() === key,
    )!;
  }

  /**
   * The columns resizing `table` to `ref` adds at its right edge or takes
   * off it, or `undefined` when the width does not change. New columns are
   * named by `names`, one per column added.
   */
  private resizeChange(
    table: TableModel,
    ref: CellRange,
    names: readonly string[] = [],
  ): ColumnChange | undefined {
    const width = table.columns.length;
    const wide = ref.right - ref.left + 1;
    if (wide === width) return undefined;
    return wide > width
      ? { index: width, names }
      : { from: wide, to: width - 1 };
  }

  /**
   * Why `table` cannot be resized to `ref`, or `undefined`. These are the
   * sheet's own reasons; what reads the table is the document's to check.
   */
  checkResize(given: TableModel, ref: CellRange): string | undefined {
    const item = this.itemFor(given);
    const { origin, current } = item;
    const table = item.table!;
    // Excel refuses a resize that moves the header row or does not overlap
    // the table (measured 2026-11-22), which the top-left cell settles.
    if (ref.top !== table.ref.top || ref.left !== table.ref.left)
      return 'its top-left cell would move';
    if (table.headerRow && ref.bottom === ref.top)
      return 'it would leave no row below the header row';
    // The totals row takes the last row with it, so the rows above it must
    // still leave a data row (Excel's own Resize refused less than that).
    if (table.totalsRow && ref.bottom - ref.top < (table.headerRow ? 2 : 1))
      return 'it would leave no data row above the totals row';
    const change = this.resizeChange(table, ref);
    // Excel takes the totals row to the new last row and the cells between
    // one row the other way (measured 2026-11-23). Doing both that and a
    // width change at once is not measured, so it stays refused.
    if (table.totalsRow && ref.bottom !== table.ref.bottom && change)
      return 'it would move its totals row and change its width at once, which xcelljs cannot do yet';
    if (origin) {
      if (!origin.plain)
        return `it is a query or XML table, which cannot be resized yet`;
      // Excel fills a calculated column into the rows it takes in
      // (measured 2026-11-22), and so does xcelljs. Two it cannot write
      // as the one cell formula they are stay refused.
      if (ref.bottom > table.ref.bottom)
        for (const formula of origin.formulas) {
          if (!formula.calculated || formula.column > ref.right - ref.left)
            continue;
          if (formula.extras)
            return 'its calculated column formula holds elements, which a cell cannot';
          if (formula.array)
            return 'its calculated column is an array formula, which cannot fill new rows yet';
        }
      if (change) {
        const width = table.ref.right - table.ref.left + 1;
        if (
          table.columns.length !== width ||
          origin.columns?.items.length !== width
        )
          return 'it does not have one column per cell across, which xcelljs cannot change';
      }
      for (const filter of [current?.filter, current?.sort])
        if (filter && filterHasExtensions(filter, origin.bindings))
          return 'its filter holds extensions, which cannot be resized yet';
    }
    // A sort state left with none of the rows or columns it sorts has
    // nothing to sort by, and xcelljs would write it away. It may be the
    // filter's child or a sibling of it.
    const last = ref.bottom - (table.totalsRow ? 1 : 0);
    for (const markup of [current?.sort, current?.filter]) {
      if (!markup) continue;
      for (const element of filterElements(markup, origin!.bindings)) {
        const local = localIn(element, NS_MAIN);
        if (local !== 'sortCondition' && local !== 'sortState') continue;
        const range = parseRange(
          getAttribute(element.node.attributes, 'ref') ?? '',
        );
        if (!range) continue;
        if (range.left > ref.right)
          return 'it would take off a column it is sorted by';
        if (range.top > last)
          return 'it would take off the rows it is sorted by';
      }
    }
    return undefined;
  }

  /**
   * What a calculated column would fill when `table` grows down to `ref`:
   * the rows below its last data row, in each calculated column the resize
   * keeps. Excel fills them (measured 2026-11-22) and skips a cell that
   * already says something, which the caller gets to decide cell by cell.
   * The formula is the one the column reads now: a rename, or a reference
   * this resize has already made `#REF!`, is in it. A table with a totals
   * row fills the rows between its old totals row and its new one, which
   * the move has left where the new data rows are (measured 2026-11-23).
   */
  fills(given: TableModel, ref: CellRange): TableFill[] {
    const item = this.itemFor(given);
    const table = item.table!;
    const fills: TableFill[] = [];
    const data = (bottom: number) => bottom - (table.totalsRow ? 1 : 0);
    const top = data(table.ref.bottom) + 1;
    const bottom = data(ref.bottom);
    if (!item.origin || bottom < top) return fills;
    item.origin.formulas.forEach((formula, index) => {
      if (!formula.calculated || formula.column > ref.right - ref.left) return;
      fills.push({
        col: table.ref.left + formula.column,
        top,
        bottom,
        first: table.ref.top + (table.headerRow ? 1 : 0),
        formula: item.current!.formulas[index]!,
      });
    });
    return fills;
  }

  /**
   * How resizing `table` to `ref` moves its cells, or `undefined` when it
   * moves none. Only a totals row does: Excel takes it to the new last row
   * and the cells between one row the other way, inside the table's columns
   * (measured 2026-11-23). It is a rotation, so no cell is written over.
   */
  resizeMove(given: TableModel, ref: CellRange): BlockMove | undefined {
    const table = this.itemFor(given).table!;
    const was = table.ref.bottom;
    if (!table.totalsRow || ref.bottom === was) return undefined;
    const step = ref.bottom > was ? -1 : 1;
    const rows = new Map<number, number>([[was, ref.bottom]]);
    for (
      let row = was + (step < 0 ? 1 : -1);
      step < 0 ? row <= ref.bottom : row >= ref.bottom;
      row -= step
    )
      rows.set(row, row + step);
    return { left: table.ref.left, right: table.ref.right, rows };
  }

  /** The columns resizing `table` to `ref` would take off it, for the cut. */
  resizeCut(table: TableModel, ref: CellRange): TableCut | undefined {
    const change = this.resizeChange(table, ref);
    if (!change || !('from' in change)) return undefined;
    return {
      table,
      names: [table.name.toLowerCase()],
      columns: new Set(
        table.columns.slice(change.from).map((c) => c.toLowerCase()),
      ),
    };
  }

  /**
   * Resizes `table` to `ref`, as Excel's Resize does (measured
   * 2026-11-22): the cells it lets go keep their values, and columns it
   * takes in are named by `names`. Only a totals row moves cells, which
   * the sheet does ({@link resizeMove}). Check with {@link checkResize}
   * first.
   */
  resize(
    given: TableModel,
    ref: CellRange,
    names: readonly string[],
  ): TableFill[] {
    const item = this.itemFor(given);
    // The model as it is now: dropping references to a column that goes
    // may have put a new one on the item.
    const table = item.table!;
    // Read before the part is written again, while the model still says
    // where the table ended and what its columns calculate.
    const fills = this.fills(table, ref);
    const change = this.resizeChange(table, ref, names);
    let columns = table.columns;
    let totals = table.totals;
    let buttons = table.buttons;
    if (change) {
      if ('from' in change) {
        columns = columns.slice(0, change.from);
        if (totals) totals = totals.slice(0, change.from);
        if (buttons) buttons = buttons.slice(0, change.from);
      } else {
        columns = [...columns, ...names];
        // A column taken in totals nothing, as Excel writes it.
        if (totals) totals = [...totals, ...names.map(() => undefined)];
        // It says nothing about its button either, so it draws one.
        if (buttons) buttons = [...buttons, ...names.map(() => true)];
      }
    }
    item.table = {
      ...table,
      ref,
      columns,
      ...(totals ? { totals } : {}),
      ...(buttons ? { buttons } : {}),
    };
    this.modified = true;
    if (!item.origin) {
      item.text = serializeTable(item.table);
      return fills;
    }
    const { origin, current } = item;
    // The filter and the sort state end on the table's last data row and
    // last column: they follow those edges out, and a delete at the edge
    // takes off what the table lets go (a filtered or sorted column).
    const end = (bottom: number) => bottom - (table.totalsRow ? 1 : 0);
    const was = { bottom: end(table.ref.bottom), right: table.ref.right };
    const now = { bottom: end(ref.bottom), right: ref.right };
    if (now.bottom > was.bottom || now.right > was.right)
      for (const key of ['filter', 'sort'] as const) {
        const markup = current![key];
        if (markup)
          current![key] = grownFilter(markup, origin.bindings, was, now);
      }
    for (const edit of shrinkEdits(table, ref))
      for (const key of ['filter', 'sort'] as const) {
        const markup = current![key];
        if (markup !== undefined)
          current![key] = shiftAutoFilter(markup, edit, origin.bindings);
      }
    item.text = rewrite(origin, item.table, current!, { change });
    if (change) {
      // Formula slots and column indexes are the old part's: read it again.
      item.origin = readOrigin(item.text);
      item.current = currentOf(item.origin);
    }
    return fills;
  }

  /**
   * What a row or column edit would do to the tables, or why it cannot be
   * done; nothing is changed. On the edited sheet (`scope.own`) tables move
   * as Excel moves them: an insert inside one grows it, one at or above its
   * first row moves it, a delete of some data rows shrinks it, and one of
   * every row removes it. Excel's own scripted edit does nothing to a table
   * whose header or totals row it deletes, or all of whose data rows it
   * deletes, and fails when it cuts into several tables at once: those are
   * refused. Columns work the same way: an insert inside a table adds
   * table columns, a delete of some of its columns removes those (listed in
   * `cut`, whose references {@link dropColumnReferences} makes `#REF!`).
   * On any sheet, formulas in table parts move like cell formulas.
   */
  planShift(edit: AxisEdit, scope: ShiftScope): TablePlan {
    const removed: TableModel[] = [];
    const cut: TableCut[] = [];
    const refuse = (reason: string): TablePlan => ({
      reason,
      removed: [],
      cut: [],
    });
    const touched: { table: TableModel; cut: boolean; whole: boolean }[] = [];
    const { at, count } = edit;
    const last = at - count - 1;
    for (const item of this.items) {
      if (!item.isTablePart) continue;
      if (!item.table) {
        // A table that cannot be read cannot move, nor its formulas.
        const name = scope.sheet.toLowerCase();
        if (
          scope.own ||
          (item.unread !== undefined &&
            readMentions(item.unread).text.includes(name))
        )
          return refuse('it has a table xcelljs cannot read');
        continue;
      }
      const { table, origin, current } = item;
      for (const [i, formula] of (current?.formulas ?? []).entries()) {
        let moved = formula;
        const refusal = refusalOf(
          () =>
            (moved = moveFormula(
              table,
              origin!.formulas[i]!,
              formula,
              edit,
              scope,
            )),
        );
        if (refusal) return refuse(refusal);
        if (moved !== formula && origin!.formulas[i]!.extras)
          return refuse(
            `a formula of table "${table.name}" holds elements xcelljs does not model, which rewriting it would lose`,
          );
      }
      if (!scope.own) continue;
      const rows = edit.axis === 'row';
      // Tables above or left of the edit stay as they are.
      if ((rows ? table.ref.bottom : table.ref.right) < at) continue;
      if (origin && !origin.plain)
        return refuse(
          `table "${table.name}" is a query or XML table, which cannot follow ${axisNoun(edit)} yet`,
        );
      for (const filter of [current?.filter, current?.sort])
        if (filter && filterHasExtensions(filter, origin!.bindings))
          return refuse(
            `the filter of table "${table.name}" holds extensions, which cannot follow ${axisNoun(edit)} yet`,
          );
      if (!rows) {
        // Columns: an insert inside a table adds table columns, one at or
        // left of its first column moves it; a delete of some of its
        // columns removes those, one of all of them removes the table.
        const { left, right } = table.ref;
        if (count > 0) {
          if (right + count > MAX_COLUMNS)
            return refuse(
              `it would push table "${table.name}" past the sheet's last column`,
            );
          if (at <= left) {
            if (at === left) touched.push({ table, cut: false, whole: false });
            continue;
          }
        } else {
          if (last < left) continue;
          if (at <= left && right <= last) {
            removed.push(table);
            touched.push({ table, cut: false, whole: true });
            continue;
          }
        }
        const width = right - left + 1;
        if (
          table.columns.length !== width ||
          (origin && origin.columns?.items.length !== width)
        )
          return refuse(
            `table "${table.name}" does not have one column per cell across, which xcelljs cannot change`,
          );
        touched.push({ table, cut: true, whole: false });
        if (count > 0) continue;
        const from = Math.max(at, left) - left;
        const to = Math.min(last, right) - left;
        const columns = new Set(
          table.columns.slice(from, to + 1).map((c) => c.toLowerCase()),
        );
        const sorted = current?.sort
          ? filterElements(current.sort, origin!.bindings)
          : [];
        for (const element of sorted) {
          if (localIn(element, NS_MAIN) !== 'sortCondition') continue;
          const range = parseRange(
            getAttribute(element.node.attributes, 'ref') ?? '',
          );
          if (range && !shiftRange(range, edit))
            return refuse(
              `it would delete a column table "${table.name}" is sorted by`,
            );
        }
        cut.push({
          table,
          names: [table.name.toLowerCase()],
          columns,
        });
        continue;
      }
      const { top, bottom } = table.ref;
      const hit =
        count > 0 ? top <= at && at <= bottom : top <= last && bottom >= at;
      if (count > 0) {
        if (bottom + count > MAX_ROWS)
          return refuse(
            `it would push table "${table.name}" past the sheet's last row`,
          );
        if (hit) touched.push({ table, cut: top < at, whole: false });
        continue;
      }
      if (!hit) continue;
      const whole = at <= top && bottom <= last;
      if (!whole) {
        const header = table.headerRow && top >= at && top <= last;
        const totals = table.totalsRow && bottom >= at && bottom <= last;
        const dataTop = top + (table.headerRow ? 1 : 0);
        const dataBottom = bottom - (table.totalsRow ? 1 : 0);
        if (header || totals)
          return refuse(
            `it would delete the ${header ? 'header' : 'totals'} row of table "${table.name}"`,
          );
        if (at <= dataTop && dataBottom <= last)
          return refuse(
            `it would delete every data row of table "${table.name}"`,
          );
      } else removed.push(table);
      touched.push({ table, cut: !whole, whole });
    }
    if (touched.length > 1 && touched.some((t) => t.cut))
      return refuse(
        `it would cut into several tables at once (${touched.map((t) => `"${t.table.name}"`).join(', ')})`,
      );
    if (
      removed.length > 0 &&
      removed.length === this.tableParts &&
      this.items.size > this.tableParts
    )
      return refuse(
        'it would remove every table, and <tableParts> also holds elements that would be lost',
      );
    return { removed, cut };
  }

  /**
   * Makes the edit {@link planShift} allowed. Returns the header cells of
   * new table columns, which must hold their names (`Column1`, …; Excel
   * names them in its own language).
   */
  shift(
    edit: AxisEdit,
    scope: ShiftScope,
  ): { row: number; col: number; name: string }[] {
    for (const table of this.planShift(edit, scope).removed)
      this.remove(table.name);
    const headers: { row: number; col: number; name: string }[] = [];
    for (const item of this.items) {
      const { table } = item;
      if (!table) continue;
      const ref = scope.own ? shiftRange(table.ref, edit)! : table.ref;
      let columns = table.columns;
      let totals = table.totals;
      let buttons = table.buttons;
      let change: ColumnChange | undefined;
      const { left, right } = table.ref;
      if (ref.right - ref.left !== right - left) {
        // A column edit inside the table (planShift allowed it).
        const { at, count } = edit;
        if (count > 0) {
          const index = at - left;
          const taken = new Set(columns.map((c) => c.toLowerCase()));
          const names: string[] = [];
          for (let n = 1; names.length < count; n++) {
            const name = `Column${n}`;
            if (taken.has(name.toLowerCase())) continue;
            taken.add(name.toLowerCase());
            names.push(name);
          }
          columns = [
            ...columns.slice(0, index),
            ...names,
            ...columns.slice(index),
          ];
          // New columns total nothing, as Excel writes them.
          if (totals)
            totals = [
              ...totals.slice(0, index),
              ...names.map(() => undefined),
              ...totals.slice(index),
            ];
          // A new column says nothing about its button, so it draws one.
          if (buttons)
            buttons = [
              ...buttons.slice(0, index),
              ...names.map(() => true),
              ...buttons.slice(index),
            ];
          if (table.headerRow)
            names.forEach((name, k) =>
              headers.push({ row: ref.top, col: at + k, name }),
            );
          change = { index, names };
        } else {
          const from = Math.max(at, left) - left;
          const to = Math.min(at - count - 1, right) - left;
          columns = [...columns.slice(0, from), ...columns.slice(to + 1)];
          if (totals)
            totals = [...totals.slice(0, from), ...totals.slice(to + 1)];
          if (buttons)
            buttons = [...buttons.slice(0, from), ...buttons.slice(to + 1)];
          change = { from, to };
        }
      }
      // A custom total is one cell's formula and moves like one, on both
      // sides: the part's `<totalsRowFormula>` (through `current`, for a
      // table read from a file) and the model a new part is written from.
      if (totals?.some((total) => total?.formula !== undefined))
        totals = totals.map((total) =>
          total?.formula === undefined
            ? total
            : { ...total, formula: shiftFormula(total.formula, edit, scope) },
        );
      const current = item.current;
      const formulas =
        current?.formulas.map((f, i) =>
          moveFormula(table, item.origin!.formulas[i]!, f, edit, scope),
        ) ?? [];
      const moved =
        formatRange(ref) !== formatRange(table.ref) ||
        formulas.some((f, i) => f !== current!.formulas[i]) ||
        (totals ?? []).some(
          (total, i) => total?.formula !== table.totals?.[i]?.formula,
        );
      if (!moved) continue;
      this.modified = true;
      item.table = {
        ...table,
        ref,
        columns,
        ...(totals ? { totals } : {}),
        ...(buttons ? { buttons } : {}),
      };
      if (!item.origin) {
        item.text = serializeTable(item.table);
        continue;
      }
      const origin = item.origin;
      if (scope.own) {
        // Filter and sort ranges end on the last data row, before a totals row.
        const end = table.totalsRow
          ? { before: table.ref.bottom - 1, after: ref.bottom - 1 }
          : undefined;
        if (current!.filter !== undefined)
          current!.filter = shiftAutoFilter(
            current!.filter,
            edit,
            origin.bindings,
            end,
          );
        if (current!.sort !== undefined)
          current!.sort = shiftAutoFilter(
            current!.sort,
            edit,
            origin.bindings,
            end,
          );
      }
      current!.formulas = formulas;
      item.text = rewrite(origin, item.table, current!, { change });
      if (change) {
        // Formula slots and column indexes are the old part's: read it again.
        item.origin = readOrigin(item.text);
        item.current = currentOf(item.origin);
      }
    }
    return headers;
  }

  /** Relationships to add to and remove from the sheet's `.rels`. */
  relationshipChanges(): {
    added: Relationship[];
    removed: ReadonlySet<string>;
  } {
    return {
      added: [...this.addedRelationships.values()],
      removed: this.removedIds,
    };
  }

  /** Table parts to write and to remove from the package. */
  partChanges(): { written: [string, string][]; removed: string[] } {
    const written: [string, string][] = [];
    for (const item of this.items)
      if (item.text !== undefined) written.push([item.partName!, item.text]);
    return { written, removed: [...this.removedParts] };
  }

  /** The children of `<tableParts>`: original markup, then new `<tablePart>`s. */
  body(): string {
    let element: NewElement | undefined;
    let xml = '';
    for (const item of this.items) {
      if (item.xml !== undefined) {
        xml += item.xml;
        continue;
      }
      element ??= this.scope.element('tablePart');
      xml += `<${element.open}${this.scope.relationshipAttributeMarkup(element, 'id', item.relationshipId!)}/>`;
    }
    return xml;
  }

  private insert(item: Item): void {
    this.items.add(item);
    if (item.isTablePart) this.tableParts++;
  }
}
