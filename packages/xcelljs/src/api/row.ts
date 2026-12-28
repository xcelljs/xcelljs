import type { StylesPart } from '../codec/styles';
import type { WorksheetPart } from '../codec/worksheet';
import type { CellStyle } from '../model/style';
import type { StyleInput } from './input';

import { getAttribute, isTrue, withAttribute } from '../codec/attributes';
import { XcellError } from '../util/errors';
import { Cell } from './cell';
import { applyStyle, checkOutlineLevel, checkSize } from './input';
import { changeStyle } from './style-change';

/** Excel's maximum row height, in points. */
export const MAX_ROW_HEIGHT = 409;

/**
 * How far a row's font reaches below its baseline, as `x14ac:dyDescent`
 * holds it: a distance in pixels (MS-XLSX), which the schema types as a
 * double. Nothing but a number that could be one is turned down.
 */
export function checkDescent(descent: number): void {
  if (!Number.isFinite(descent) || descent < 0)
    throw new XcellError(
      `invalid row descent: ${JSON.stringify(descent)} (expected a number from 0)`,
    );
}

/**
 * The height of the sheet's rows that have none of their own. Excel reads
 * `defaultRowHeight` only where `customHeight` says the sheet set it: the
 * same file with the flag opened at the 30 points it asked for and
 * without it at 15, the workbook's own default (16.115.2 measured,
 * 2026-12-03). So the two are written together.
 */
export function setDefaultRowHeight(part: WorksheetPart, height: number): void {
  checkSize('default row height', height, MAX_ROW_HEIGHT);
  part.setSheetFormatAttribute('defaultRowHeight', String(height));
  part.setSheetFormatAttribute('customHeight', '1');
}

/**
 * A handle to one row's properties. Like {@link Cell}, it holds no data: the
 * row attributes live in the sheet, and unknown ones are kept as they are.
 */
export class Row {
  /** @internal */
  constructor(
    private readonly styles: StylesPart,
    private readonly part: WorksheetPart,
    /** 1-based row number. */
    readonly index: number,
  ) {}

  private get(name: string): string | undefined {
    return getAttribute(this.part.rowAttributes(this.index), name);
  }

  /** Height in points, or `undefined` for the sheet's default height. */
  get height(): number | undefined {
    const ht = this.get('ht');
    return ht === undefined ? undefined : Number(ht);
  }

  /**
   * @internal Turns down a height, hiding, outline level or style this
   * row cannot be given, changing nothing. Each setter's own first
   * step, so asking here says exactly what writing would say.
   */
  check(input: {
    height?: number | undefined;
    hidden?: boolean;
    outlineLevel?: number;
    style?: StyleInput;
  }): void {
    if (input.height !== undefined)
      checkSize('row height', input.height, MAX_ROW_HEIGHT);
    if (input.hidden !== undefined && typeof input.hidden !== 'boolean')
      throw new TypeError('hidden must be true or false');
    if (input.outlineLevel !== undefined) checkOutlineLevel(input.outlineLevel);
    if (input.style !== undefined)
      applyStyle(this.styles.resolve(this.styleIndex()), input.style);
  }

  set height(height: number | undefined) {
    if (height !== undefined) checkSize('row height', height, MAX_ROW_HEIGHT);
    this.part.updateRow(this.index, (a) =>
      withAttribute(
        withAttribute(
          a,
          'ht',
          height === undefined ? undefined : String(height),
        ),
        'customHeight',
        height === undefined ? undefined : '1',
      ),
    );
  }

  get hidden(): boolean {
    return isTrue(this.get('hidden'));
  }

  set hidden(hidden: boolean) {
    if (typeof hidden !== 'boolean')
      throw new TypeError('hidden must be true or false');
    this.part.updateRow(this.index, (a) =>
      withAttribute(a, 'hidden', hidden ? '1' : undefined),
    );
  }

  /** Outline (grouping) level, 0–7. */
  get outlineLevel(): number {
    return Number(this.get('outlineLevel') ?? 0);
  }

  set outlineLevel(level: number) {
    checkOutlineLevel(level);
    this.part.updateRow(this.index, (a) =>
      withAttribute(a, 'outlineLevel', level === 0 ? undefined : String(level)),
    );
  }

  /**
   * The row's default style: what its empty cells show, and what a cell typed
   * into the row starts with. Cells that already have their own style keep it.
   */
  get style(): CellStyle {
    return this.styles.resolve(this.styleIndex());
  }

  set style(input: StyleInput) {
    const styles = this.styles;
    const current = this.styleIndex();
    const next = changeStyle(styles, current, input);
    this.part.updateRow(this.index, (a) =>
      withAttribute(withAttribute(a, 's', String(next)), 'customFormat', '1'),
    );
  }

  /**
   * Takes the row's own format away, so that its cells show the columns'
   * formats again. Assigning the default style is not the same: that still
   * marks the row as carrying a format of its own.
   */
  clearStyle(): void {
    this.part.updateRow(this.index, (a) =>
      withAttribute(
        withAttribute(a, 's', undefined),
        'customFormat',
        undefined,
      ),
    );
  }

  /**
   * Whether the row sets a format of its own (`row@customFormat`), which the
   * cells in it show unless they have one of their own. A row that sets one
   * overrides the columns' formats, as Excel has it.
   */
  get hasOwnStyle(): boolean {
    return isTrue(this.get('customFormat'));
  }

  cell(col: number): Cell {
    return new Cell(this.styles, this.part, this.index, col);
  }

  private styleIndex(): number {
    return isTrue(this.get('customFormat')) ? Number(this.get('s') ?? 0) : 0;
  }
}
