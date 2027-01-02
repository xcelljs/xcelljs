/**
 * A cell's, a row's or a column's format, handed over so that changing it
 * in place changes the sheet, as ExcelJS's own objects do:
 * `cell.font.bold = true`, `cell.style.numFmt = '0.00'`.
 */
import type { CellStyle, StyleInput } from '@xcelljs/core';

import type { CompatStyle } from './style';

import { Live } from './live';
import {
  alignmentOf,
  borderOf,
  fillOf,
  fontOf,
  numFmtOf,
  protectionOf,
  replacedAlignment,
  replacedBorder,
  replacedFont,
  replacedProtection,
  toCoreFill,
} from './style';

export type PartName = keyof CompatStyle;
type Part<N extends PartName> = NonNullable<CompatStyle[N]>;
/** The parts that are objects, and so can be changed in place. */
type ObjectPart = Exclude<PartName, 'numFmt'>;

/** What the format is on. */
export interface StyleHome {
  /** The format it shows. */
  shown(): CellStyle;
  /** The workbook's own format, which reads as no format at all. */
  fallback(): CellStyle;
  /** How often rows and columns of the sheet have moved (`Worksheet.moves`). */
  moves(): number;
  /** What to call it in a message: `A1`, `row 3`. */
  name(): string;
  /** Takes a change made inside a part to the sheet. */
  changed(name: ObjectPart, patch: StyleInput, was: unknown): void;
  /** What `style[name] = value` does. */
  assign(name: PartName, value: CompatStyle[PartName] | undefined): void;
}

/** How each part is read, `undefined` where the format has none of its own. */
const READ: {
  readonly [N in PartName]: (
    style: CellStyle,
    fallback: CellStyle,
  ) => Part<N> | undefined;
} = {
  numFmt: numFmtOf,
  font: fontOf,
  fill: fillOf,
  border: borderOf,
  alignment: alignmentOf,
  protection: protectionOf,
};

const NAMES = Object.keys(READ) as PartName[];

/** The patch that makes a part exactly `value`, and the default for none. */
export function patchOf(
  name: PartName,
  value: CompatStyle[PartName] | null | undefined,
  fallback: CellStyle,
): StyleInput {
  switch (name) {
    case 'numFmt':
      return {
        numberFormat: (value as string | null) ?? fallback.numberFormat,
      };
    case 'font':
      return { font: replacedFont(value as Part<'font'> | null, fallback) };
    case 'fill':
      return {
        fill:
          value === null || value === undefined
            ? fallback.fill
            : toCoreFill(value as Part<'fill'>),
      };
    case 'border':
      return { border: replacedBorder(value as Part<'border'> | null) };
    case 'alignment':
      return {
        alignment: replacedAlignment(value as Part<'alignment'> | null),
      };
    case 'protection':
      return {
        protection: replacedProtection(value as Part<'protection'> | null),
      };
  }
}

/**
 * What tells one part from another with `===`. The core keeps one object
 * for each font, fill and border a workbook has; the other two come with
 * the whole format, so the same one can be two objects.
 */
export function markOf(name: PartName, style: CellStyle): unknown {
  switch (name) {
    case 'numFmt':
      return style.numberFormat;
    case 'alignment':
    case 'protection':
      return JSON.stringify(style[name]);
    default:
      return style[name];
  }
}

/** A whole format handed over. */
interface Whole {
  readonly proxy: CompatStyle;
  readonly plain: CompatStyle;
  /** What tells each part, after how often the sheet had moved. */
  readonly marks: unknown[];
  /** Set once another format was assigned in its place. */
  cut: boolean;
}

/** The format of one place, as the handle on that place gives it out. */
export class LiveStyle {
  private parts: { [N in ObjectPart]?: Live<Part<N>> } = {};
  /** How often the sheet had moved when the parts here were read. */
  private moves: number;
  private whole: Whole | undefined;

  constructor(private readonly home: StyleHome) {
    this.moves = home.moves();
  }

  /** One part, the same object each time for as long as it stands. */
  part<N extends ObjectPart>(name: N): Part<N> | undefined {
    return this.read(name, this.home.shown());
  }

  private read<N extends ObjectPart>(
    name: N,
    shown: CellStyle,
  ): Part<N> | undefined {
    const { home } = this;
    const moves = home.moves();
    if (moves !== this.moves) {
      this.parts = {};
      this.moves = moves;
    }
    const mark = markOf(name, shown);
    const held = this.parts[name] as Live<Part<N>> | undefined;
    if (held?.stands(mark)) return held.value;
    const plain = READ[name](shown, home.fallback());
    if (plain === undefined) return undefined;
    const live = new Live<Part<N>>(
      plain,
      {
        // Where rows or columns have moved, another cell may be here now,
        // and one that looks the same is not the one this was read from.
        mark: () =>
          home.moves() === moves ? markOf(name, home.shown()) : MOVED,
        write: (value, was) => {
          home.changed(name, patchOf(name, value, home.fallback()), was);
        },
        name: () => `the ${name} of ${home.name()}`,
      },
      mark,
    );
    (this.parts as Record<string, unknown>)[name] = live;
    return live.value;
  }

  /** Said once a part has been assigned, `given` being what it was given. */
  assigned(name: PartName, given: unknown): void {
    if (name !== 'numFmt') this.parts[name]?.replacedBy(given);
    if (this.whole !== undefined) this.refresh(this.whole, name);
  }

  /** The whole format: an object holding only the parts there are. */
  style(): CompatStyle {
    const shown = this.home.shown();
    const marks = [
      this.home.moves(),
      ...NAMES.map((name) => markOf(name, shown)),
    ];
    if (this.whole?.marks.every((mark, at) => mark === marks[at]))
      return this.whole.proxy;
    const plain: CompatStyle = {};
    for (const name of NAMES) this.fill(plain, name, shown);
    const whole: Whole = {
      plain,
      marks,
      cut: false,
      proxy: new Proxy(plain, {
        set: (_, key, value: unknown) => this.put(whole, key, value),
        deleteProperty: (_, key) => this.put(whole, key, undefined),
      }),
    };
    this.whole = whole;
    return whole.proxy;
  }

  /** Said once the whole format has been assigned. */
  styleAssigned(given: CompatStyle | null | undefined): void {
    if (given !== undefined && given === this.whole?.proxy) return;
    if (this.whole !== undefined) this.whole.cut = true;
    this.whole = undefined;
    for (const live of Object.values(this.parts))
      if (!Object.values(given ?? {}).includes(live.value as never))
        live.replacedBy(undefined);
  }

  /** `style[key] = value`, or taking it out. */
  private put(whole: Whole, key: PropertyKey, value: unknown): boolean {
    // One the place no longer holds, or a key no format has, is changed
    // without reaching the sheet, as in ExcelJS.
    if (whole.cut || !(NAMES as PropertyKey[]).includes(key))
      return value === undefined
        ? Reflect.deleteProperty(whole.plain, key)
        : Reflect.set(whole.plain, key, value);
    const name = key as PartName;
    this.home.assign(name, (value ?? undefined) as never);
    this.assigned(name, value);
    if (whole !== this.whole) this.refresh(whole, name);
    return true;
  }

  /** Says in the whole what has become of one part. */
  private refresh(whole: Whole, name: PartName): void {
    const shown = this.home.shown();
    whole.marks[NAMES.indexOf(name) + 1] = markOf(name, shown);
    this.fill(whole.plain, name, shown);
  }

  private fill(plain: CompatStyle, name: PartName, shown: CellStyle): void {
    const value =
      name === 'numFmt'
        ? numFmtOf(shown, this.home.fallback())
        : this.read(name, shown);
    if (value === undefined) delete plain[name];
    else (plain as Record<string, unknown>)[name] = value;
  }
}

/** No mark of a place: what {@link StyleHome.moves} has carried off. */
const MOVED = Symbol('moved');
